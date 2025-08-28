VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmAdvLic 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   Caption         =   "Advance License Module"
   ClientHeight    =   4905
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   9315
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
   ScaleHeight     =   4905
   ScaleWidth      =   9315
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TxtImpCurrrate 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   7080
      TabIndex        =   23
      Top             =   3720
      Width           =   1455
   End
   Begin VB.TextBox TxtCurrrate 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   7080
      TabIndex        =   7
      Top             =   3120
      Width           =   1455
   End
   Begin VB.TextBox TxtAmtUSD 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   375
      Left            =   2280
      TabIndex        =   9
      Top             =   3720
      Width           =   2295
   End
   Begin VB.TextBox TxtAmtRs 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   2280
      TabIndex        =   6
      Top             =   3120
      Width           =   2295
   End
   Begin VB.TextBox TxtQty 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   2280
      TabIndex        =   5
      Top             =   2520
      Width           =   2295
   End
   Begin VB.ComboBox CmbOD 
      Appearance      =   0  'Flat
      Height          =   330
      ItemData        =   "FrmAdvLic.frx":0000
      Left            =   2280
      List            =   "FrmAdvLic.frx":000A
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   2040
      Width           =   2295
   End
   Begin VB.ComboBox CmbGrade 
      Appearance      =   0  'Flat
      Height          =   330
      Left            =   2280
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1560
      Width           =   2295
   End
   Begin VB.TextBox TxtLicNo 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   2280
      TabIndex        =   0
      Top             =   360
      Width           =   4575
   End
   Begin MSComCtl2.DTPicker txtLicDate 
      Height          =   375
      Left            =   2280
      TabIndex        =   1
      Top             =   960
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
      Format          =   68485121
      CurrentDate     =   40985
   End
   Begin MSComCtl2.DTPicker TxtLicExpDate 
      Height          =   375
      Left            =   7680
      TabIndex        =   2
      Top             =   960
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
      Format          =   68485121
      CurrentDate     =   40985
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   7950
      TabIndex        =   18
      Top             =   4320
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmAdvLic.frx":0019
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   985662
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   6840
      TabIndex        =   8
      Top             =   4320
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmAdvLic.frx":0573
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   985662
   End
   Begin MSComCtl2.DTPicker TxtLicImpExpDate 
      Height          =   375
      Left            =   7680
      TabIndex        =   21
      Top             =   1560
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
      Format          =   68485121
      CurrentDate     =   40985
   End
   Begin VB.Label Label11 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Import USD Rate"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   5040
      TabIndex        =   22
      Top             =   3720
      Width           =   1935
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "License Import Expiry Date"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   5040
      TabIndex        =   20
      Top             =   1560
      Width           =   2295
   End
   Begin VB.Label Label10 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "USD Rate"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   5040
      TabIndex        =   19
      Top             =   3120
      Width           =   1935
   End
   Begin VB.Label Label9 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Amt In USD$"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   240
      TabIndex        =   17
      Top             =   3720
      Width           =   1935
   End
   Begin VB.Label Label8 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Amt In INR"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   240
      TabIndex        =   16
      Top             =   3120
      Width           =   1935
   End
   Begin VB.Label Label7 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Qty In KGS"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   240
      TabIndex        =   15
      Top             =   2520
      Width           =   2055
   End
   Begin VB.Label Label6 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "OD"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   240
      TabIndex        =   14
      Top             =   2040
      Width           =   2055
   End
   Begin VB.Label Label5 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Grade"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   240
      TabIndex        =   13
      Top             =   1560
      Width           =   2055
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "License Export Expiry Date"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   5040
      TabIndex        =   12
      Top             =   960
      Width           =   2415
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "License Date"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   240
      TabIndex        =   11
      Top             =   960
      Width           =   2055
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Advance License No."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   240
      TabIndex        =   10
      Top             =   360
      Width           =   2055
   End
End
Attribute VB_Name = "FrmAdvLic"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
 Private Sub cmdcancel_Click()
    Unload Me
End Sub

Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub cmdsave_Click()
    If TxtLicNo.text = "" Then
        MsgBox "Lic Number Not Entered! ", vbOKOnly + vbCritical
        Exit Sub
    End If
    If TxtQty.text = "" Then
        MsgBox "Qty Not Entered! ", vbOKOnly + vbCritical
        Exit Sub
    End If
    If TxtAmtRs.text = "" Then
        MsgBox "Amt in RS Not Entered! ", vbOKOnly + vbCritical
        Exit Sub
    End If
    If TxtAmtUSD.text = "" Then
        MsgBox "Amt in USD Not Entered! ", vbOKOnly + vbCritical
        Exit Sub
    End If
    If CmbGrade.text = "" Then
        MsgBox "Grade Not Selected! ", vbOKOnly + vbCritical
        Exit Sub
    End If
    If CmbOD.text = "" Then
        MsgBox "OD Not Selected! ", vbOKOnly + vbCritical
        Exit Sub
    End If
    If FindValue("SElect Isnull(LicNo,'') From AdvanceLic Where LicNo = '" + TxtLicNo.text + "'") <> "" Then
        MsgBox "Lic Number Already exist! ", vbOKOnly + vbCritical
        Exit Sub
    End If
    Dim mRs As New ADODB.Recordset
    CnnDatabase.BeginTrans
            
                OpenRsAdd mRs, "AdvanceLic", ""
                With mRs
                    .AddNew
                    NullValueChange mRs
                    !userid = FrmPassWord.gUser
                    !Branch = "HO"
                    !Licno = TxtLicNo.text
                    !LicDate = txtLicDate.Value
                    !ExpDate = TxtLicExpDate.Value
                    'Qty Money,AmtINR Money,AmtUSD Money,Grade varchar(100),OD Varchar(100),QtyImp Money,QtyExp  Money,AmtImpINR Money,AmtExpINR  Money,AmtImpUSD Money,AmtExpUSD Money
                    !Qty = Val(TxtQty.text)
                    !AmtInr = Val(TxtAmtRs.text)
                    !AMtUsd = Val(TxtAmtUSD.text)
                    !Grade = CmbGrade.text
                    If CmbOD.text = "<42" Then
                        !OD = "41.99"
                    Else
                        !OD = "42"
                    End If
                    !QtyImp = 0
                    !QtyExp = 0
                    !AmtImpINR = 0
                    !AmtImpUSD = 0
                    !AMtExpINR = 0
                    !CurrRate = Val(TxtCurrrate.text)
                    !ImpCurrRate = Val(TxtImpCurrrate.text)
                    !AmtExpUSD = 0
                    !ImpExpDate = Format(TxtLicImpExpDate.Value)
                    .Update
                End With
                mRs.Close
    CnnDatabase.CommitTrans
    MsgBox "Save Successfully", vbOKOnly + vbInformation
    TxtLicNo.text = ""
    ComboDataSelect CmbGrade, ""
    ComboDataSelect CmbOD, ""
    TxtQty.text = ""
    TxtAmtRs.text = ""
    TxtAmtUSD.text = ""
    TxtCurrrate.text = ""
End Sub

Private Sub Form_Load()
    If FindValue("SELECT Distinct isnull(Table_Name,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'AdvanceLic'") = "" Then
        CnnDatabase.Execute "Create Table AdvanceLic (UserId varchar(100),Branch Varchar(6),LicNo varchar(254),LicDate Datetime,ExpDate Datetime,Qty Money,AmtINR Money,AmtUSD Money,Grade varchar(100),OD Varchar(100),QtyImp Money,QtyExp  Money,AmtImpINR Money,AmtExpINR  Money,AmtImpUSD Money,AmtExpUSD Money,Currrate money) "
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'AdvanceLic'  And COLUMN_NAME ='ImpExpDate'") = "" Then
        CnnDatabase.Execute "Alter Table AdvanceLic Add ImpExpDate DateTime"
        CnnDatabase.Execute "Update AdvanceLic Set ImpExpDate='' "
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'AdvanceLic'  And COLUMN_NAME ='ImpCurrrate'") = "" Then
        CnnDatabase.Execute "Alter Table AdvanceLic Add ImpCurrrate money"
        CnnDatabase.Execute "Update AdvanceLic Set ImpCurrrate=0 "
    End If
    txtLicDate = Now
    TxtLicExpDate.Value = Now
    TxtLicImpExpDate.Value = Now
  '  Me.Top = 500
  '  Me.Left = 550
    Call comboboxaddfromdata(CmbGrade, "SElect Dft From Allocations Where Name='Grade' Order By Dft", "Dft")
 '   Call comboboxaddfromdata(CmbOD, "SElect Dft From Allocations Where Name='OD' Order By Dft", "Dft")
End Sub

Private Sub TxtCurrrate_Change()
    If Val(TxtAmtRs.text) <> 0 And Val(TxtCurrrate.text) <> 0 Then
        TxtAmtUSD.text = Round(Val(TxtAmtRs.text) / Val(TxtCurrrate.text), 2)
    Else
        TxtAmtUSD.text = ""
    End If
End Sub
