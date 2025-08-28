VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmLicInput 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "License Input"
   ClientHeight    =   5190
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   10875
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form2"
   MDIChild        =   -1  'True
   ScaleHeight     =   5190
   ScaleWidth      =   10875
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   2415
      Left            =   240
      ScaleHeight     =   2415
      ScaleWidth      =   9135
      TabIndex        =   11
      Top             =   1560
      Width           =   9135
      Begin VB.TextBox txtLicNo 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   2040
         TabIndex        =   15
         Top             =   0
         Width           =   4095
      End
      Begin VB.TextBox txtValue 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   2040
         TabIndex        =   13
         Top             =   480
         Width           =   2055
      End
      Begin VB.TextBox txtNarr 
         Appearance      =   0  'Flat
         Height          =   1215
         Left            =   2040
         MultiLine       =   -1  'True
         TabIndex        =   12
         Top             =   960
         Width           =   4095
      End
      Begin MSComCtl2.DTPicker ExpDate 
         Height          =   375
         Left            =   7680
         TabIndex        =   14
         Top             =   480
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   661
         _Version        =   393216
         Format          =   100073473
         CurrentDate     =   42601
      End
      Begin MSComCtl2.DTPicker LicDate 
         Height          =   375
         Left            =   7680
         TabIndex        =   16
         Top             =   0
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   661
         _Version        =   393216
         Format          =   100073473
         CurrentDate     =   42601
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "License No."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   0
         TabIndex        =   21
         Top             =   0
         Width           =   1020
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "License Date"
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
         Left            =   6360
         TabIndex        =   20
         Top             =   0
         Width           =   1335
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "Expiry Date"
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
         Left            =   6360
         TabIndex        =   19
         Top             =   480
         Width           =   1335
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Value"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   0
         TabIndex        =   18
         Top             =   480
         Width           =   495
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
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
         Height          =   210
         Left            =   0
         TabIndex        =   17
         Top             =   960
         Width           =   780
      End
   End
   Begin MSComCtl2.DTPicker Submitdate 
      Height          =   375
      Left            =   7320
      TabIndex        =   3
      Top             =   240
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   661
      _Version        =   393216
      Format          =   100073473
      CurrentDate     =   42601
   End
   Begin VB.ComboBox CmbPort 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2280
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   240
      Width           =   3255
   End
   Begin XButtons.XButton cmdGenerate 
      Height          =   465
      Left            =   9120
      TabIndex        =   4
      Top             =   240
      Width           =   1470
      _ExtentX        =   2593
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Generate"
      Picture         =   "FrmLicInput.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   394276
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   9390
      TabIndex        =   9
      Top             =   4200
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmLicInput.frx":03D2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   394276
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   8280
      TabIndex        =   10
      Top             =   4200
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmLicInput.frx":092C
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   394276
   End
   Begin VB.Label lblMeisAmt 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "0.00"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   210
      Left            =   8880
      TabIndex        =   8
      Top             =   960
      Width           =   375
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Total MEIS Amt"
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
      Left            =   5760
      TabIndex        =   7
      Top             =   960
      Width           =   1935
   End
   Begin VB.Label lblNos 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "0.00"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   210
      Left            =   2280
      TabIndex        =   6
      Top             =   960
      Width           =   375
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Numbers of Invoices"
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
      TabIndex        =   5
      Top             =   960
      Width           =   1935
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Submit Date"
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
      Left            =   5760
      TabIndex        =   2
      Top             =   240
      Width           =   1335
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Port Of Loading"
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
      TabIndex        =   0
      Top             =   240
      Width           =   1575
   End
End
Attribute VB_Name = "FrmLicInput"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdGenerate_Click()
    Dim mAbc As New ADODB.Recordset
  Dim mVal As Double, mC As Double
    mC = 0: mVal = 0
    mAbc.Open "Select * from DocumentManage Where Branch ='HO' And Port = '" + CmbPort.text + "' And convert(datetime,MEISSubmitDate,103)='" + Format(Submitdate.Value, "DD-MMM-YYYY") + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
                    If mAbc.EOF <> True Then
                        Do While mAbc.EOF <> True
                            mC = mC + 1
                            mVal = Val(mVal) + Val(mAbc!MISCAmt)
                            mAbc.MoveNext
                        Loop
                    End If
    mAbc.Close
    lblNos.Caption = mC
    lblMeisAmt.Caption = mVal
    Picture1.Enabled = True
    txtLicNo.text = ""
    txtValue.text = ""
    txtNarr.text = ""
    LicDate.Value = Now
    ExpDate.Value = Now
End Sub

Private Sub cmdsave_Click()
    If txtLicNo.text = "" Then
        MsgBox "Please enter License number", vbOKOnly + vbInformation
        Exit Sub
    End If
    If txtValue.text = "" Then
        MsgBox "Please enter Lic Value", vbOKOnly + vbInformation
        Exit Sub
    End If
    If CmbPort.text = "" Then
        MsgBox "Please Select Port First", vbOKOnly + vbInformation
        Exit Sub
    End If
    Dim mRs As New ADODB.Recordset
    CnnDatabase.BeginTrans
            CnnDatabase.Execute "Delete From LicManage Where Branch = 'HO' And Port ='" + CmbPort.text + "' And Submitdate = '" + Format(Submitdate.Value, "DD-MMM-YYYY") + "'"
                OpenRsAdd mRs, "LicManage", ""
                With mRs
                    .AddNew
                    NullValueChange mRs
                    !userid = FrmPassWord.gUser
                    !Branch = "HO"
                    !Port = CmbPort.text
                    !Licno = txtLicNo.text
                    !LicDate = LicDate.Value
                    !ExpDate = ExpDate.Value
                    !Narr = txtNarr.text
                    !Submitdate = Submitdate.Value
                    !licValue = Val(txtValue.text)
                    !nosofInv = Val(lblNos.Caption)
                    !MEISAMt = Val(lblMeisAmt.Caption)
                    Dim mAbc As New ADODB.Recordset, mLicNo As String
                    mLicNo = ""
                    mAbc.Open "Select * from DocumentManage Where Branch ='HO' And Port = '" + CmbPort.text + "' And convert(datetime,MEISSubmitDate,103) = '" + Format(Submitdate.Value, "DD-MMM-YYYY") + "'", CnnDatabase, adOpenKeyset, adLockOptimistic, adCmdText
                    If mAbc.EOF <> True Then
                        Do While mAbc.EOF <> True
                            mAbc!Licno = txtLicNo.text
                            mLicNo = IIf(mLicNo = "", mAbc!InvNo, mLicNo + "," + mAbc!InvNo)
                            mAbc.Update
                            mAbc.MoveNext
                        Loop
                    End If
                    mAbc.Close
                    !InvDet = mLicNo
                    .Update
                End With
                mRs.Close
            CnnDatabase.CommitTrans
            MsgBox "Save Successfully", vbOKOnly + vbInformation
            Picture1.Enabled = False
End Sub

Private Sub Form_Load()
    Dim mRs As New ADODB.Recordset
    mRs.Open "Select Distinct Port From DocumentManage Where MEISSubmitdate<>''", CnnDatabase, adOpenDynamic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            CmbPort.AddItem mRs.Fields(0)
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    If FindValue("SELECT Distinct isnull(Table_Name,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'LICManage'") = "" Then
        CnnDatabase.Execute "Create Table LICManage (UserId varchar(100),Branch Varchar(6),LicNo varchar(254),LicDate Datetime,ExpDate Datetime,MEISAmt Money,NosofInv Money,LicValue Money,Narr Text,InvDet Text,Port varchar(100),SubmitDate Datetime) "
    End If
End Sub

 
