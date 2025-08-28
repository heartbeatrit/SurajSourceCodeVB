VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmDelyScheduleNew 
   Appearance      =   0  'Flat
   BackColor       =   &H80000004&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   3975
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   8070
   ControlBox      =   0   'False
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
   MinButton       =   0   'False
   ScaleHeight     =   3975
   ScaleWidth      =   8070
   Begin VB.TextBox TxtCno5 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   5640
      TabIndex        =   33
      Top             =   2880
      Width           =   2295
   End
   Begin VB.TextBox TxtCno4 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   5640
      TabIndex        =   32
      Top             =   2400
      Width           =   2295
   End
   Begin VB.TextBox TxtCno3 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   5640
      TabIndex        =   31
      Top             =   1920
      Width           =   2295
   End
   Begin VB.TextBox TxtCno2 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   5640
      TabIndex        =   30
      Top             =   1440
      Width           =   2295
   End
   Begin VB.TextBox TxtCno1 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   5640
      TabIndex        =   29
      Top             =   960
      Width           =   2295
   End
   Begin SSLProd.numtxt TxtMtrqty1 
      Height          =   375
      Left            =   4080
      TabIndex        =   19
      Top             =   960
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
   End
   Begin SSLProd.numtxt TxtDelQty1 
      Height          =   375
      Left            =   2520
      TabIndex        =   18
      Top             =   960
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
   End
   Begin VB.TextBox TxtNoofdays5 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   120
      TabIndex        =   9
      Top             =   2880
      Width           =   615
   End
   Begin VB.TextBox TxtNoofdays4 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   120
      TabIndex        =   7
      Top             =   2400
      Width           =   615
   End
   Begin VB.TextBox TxtNoofdays3 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   120
      TabIndex        =   5
      Top             =   1920
      Width           =   615
   End
   Begin VB.TextBox TxtNoofdays2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   120
      TabIndex        =   3
      Top             =   1440
      Width           =   615
   End
   Begin MSComCtl2.DTPicker DtpdelDate1 
      Height          =   375
      Left            =   960
      TabIndex        =   2
      Top             =   960
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   92536833
      CurrentDate     =   41453
   End
   Begin VB.TextBox txtNoofdays1 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   120
      TabIndex        =   1
      Top             =   960
      Width           =   615
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   6870
      TabIndex        =   14
      Top             =   3450
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmDelyScheduleNew.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   5507466
   End
   Begin XButtons.XButton cmdAccept 
      Height          =   465
      Left            =   5760
      TabIndex        =   11
      Top             =   3450
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Accept"
      Picture         =   "FrmDelyScheduleNew.frx":055A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   5507466
   End
   Begin XButtons.XButton cmdexit 
      Height          =   345
      Left            =   7680
      TabIndex        =   15
      Top             =   15
      Width           =   375
      _ExtentX        =   661
      _ExtentY        =   609
      ForeColor       =   0
      ImageLeft       =   2.533
      Picture         =   "FrmDelyScheduleNew.frx":092C
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   5507466
   End
   Begin MSComCtl2.DTPicker DTPdelDate2 
      Height          =   375
      Left            =   960
      TabIndex        =   4
      Top             =   1440
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   92536833
      CurrentDate     =   41453
   End
   Begin MSComCtl2.DTPicker DTPdelDate3 
      Height          =   375
      Left            =   960
      TabIndex        =   6
      Top             =   1920
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   92536833
      CurrentDate     =   41453
   End
   Begin MSComCtl2.DTPicker DTPdelDate4 
      Height          =   375
      Left            =   960
      TabIndex        =   8
      Top             =   2400
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   92536833
      CurrentDate     =   41453
   End
   Begin MSComCtl2.DTPicker DTPdelDate5 
      Height          =   375
      Left            =   960
      TabIndex        =   10
      Top             =   2880
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   92536833
      CurrentDate     =   41453
   End
   Begin SSLProd.numtxt TxtDelQty2 
      Height          =   375
      Left            =   2520
      TabIndex        =   20
      Top             =   1440
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
   End
   Begin SSLProd.numtxt TxtDelQty3 
      Height          =   375
      Left            =   2520
      TabIndex        =   21
      Top             =   1920
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
   End
   Begin SSLProd.numtxt TxtDelQty4 
      Height          =   375
      Left            =   2520
      TabIndex        =   22
      Top             =   2400
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
   End
   Begin SSLProd.numtxt TxtDelQty5 
      Height          =   375
      Left            =   2520
      TabIndex        =   23
      Top             =   2880
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
   End
   Begin SSLProd.numtxt TxtMtrqty2 
      Height          =   375
      Left            =   4080
      TabIndex        =   24
      Top             =   1440
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
   End
   Begin SSLProd.numtxt TxtMtrqty3 
      Height          =   375
      Left            =   4080
      TabIndex        =   25
      Top             =   1920
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
   End
   Begin SSLProd.numtxt TxtMtrqty4 
      Height          =   375
      Left            =   4080
      TabIndex        =   26
      Top             =   2400
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
   End
   Begin SSLProd.numtxt TxtMtrqty5 
      Height          =   375
      Left            =   4080
      TabIndex        =   27
      Top             =   2880
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Container No"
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
      Left            =   6120
      TabIndex        =   28
      Top             =   600
      Width           =   1215
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Qty in Mtrs"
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
      Left            =   4080
      TabIndex        =   17
      Top             =   600
      Width           =   1215
   End
   Begin VB.Shape Shape2 
      BackStyle       =   1  'Opaque
      Height          =   615
      Left            =   -120
      Top             =   3360
      Width           =   8655
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Delivery Schedule"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   120
      TabIndex        =   16
      Top             =   60
      Width           =   1725
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H80000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H80000000&
      Height          =   375
      Left            =   0
      Top             =   0
      Width           =   8535
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Qty"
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
      Left            =   2400
      TabIndex        =   13
      Top             =   600
      Width           =   1215
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Delivery Date"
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
      Left            =   960
      TabIndex        =   12
      Top             =   600
      Width           =   1575
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Days."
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
      Left            =   120
      TabIndex        =   0
      Top             =   600
      Width           =   615
   End
End
Attribute VB_Name = "FrmDelyScheduleNew"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Public mTempDelyAddon As String, mYearCode As String, msubtype As String, mItemCode As String, mAllocWithUpdate As String
    Public mSno As String, mtype As String, mQty As Double, mqty2 As Currency, mAllocStr As String
    Public mUpdateQty As Currency, mUpdateQty2 As Currency
    Dim mRow As Integer, mFormOpen As Boolean
    Public medit As String
Private Sub cmdaccept_Click()
    If gSubtype = "OS" Then
        If Val(TxtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(TxtDelQty5.text) > Val(FrmOrders.LblPending.Caption) Then
            MsgBox "Entered Qty is grater than Main Qty, Please change qty", vbOKOnly + vbInformation
            Exit Sub
        End If
        If Val(TxtMtrqty1.text) + Val(TxtMtrqty2.text) + Val(TxtMtrqty3.text) + Val(TxtMtrqty4.text) + Val(TxtMtrqty5.text) > Val(FrmOrders.lblQty2.Caption) Then
            MsgBox "Entered second Qty is grater than Main second Qty, Please change second qty", vbOKOnly + vbInformation
            Exit Sub
        End If
    Else
        If Val(TxtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(TxtDelQty5.text) > Val(FrmIndentPR.txtqty.text) Then
            MsgBox "Entered Qty is grater than Main Qty, Please change qty", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
    If Val(TxtDelQty1.text) <> 0 Then TempSaveData
    medit = "Edit"
    Me.Hide
End Sub

Private Sub cmdcancel_Click()
    TextBoxBlank Me, ""
    Me.Hide
    'DelDate(1).Value = Format(Now, "dd-mmm-yyyy")
    'DelDate(2).Value = Format(Now, "dd-mmm-yyyy")
    'DelDate(3).Value = Format(Now, "dd-mmm-yyyy")
    'DelDate(4).Value = Format(Now, "dd-mmm-yyyy")
    'DelDate(0).Value = Format(Now, "dd-mmm-yyyy")
End Sub
Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub Form_Activate()
    CenterMe Me
    If FindValue("Select COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'DlySchedule'  And COLUMN_NAME ='ContainerNo'") = "" Then
        CnnDatabase.Execute "Alter Table DlySchedule Add ContainerNo Varchar(254)"
        CnnDatabase.Execute "Update DlySchedule Set ContainerNo = '' "
    End If
    If gSubtype = "OS" Then
        If FrmDelyScheduleNew.medit = "" Then
            EditData
        Else
            GetData
        End If
    Else
        GetData
    End If
End Sub
Private Sub Form_Load()
'    If UCase(gEntrymode) = "ADD" And Val(txtDelQty1.text) = 0 Then
'        DtpdelDate1.Value = Format(Now, "dd-mmm-yyyy")
'        DTPdelDate2.Value = Format(Now, "dd-mmm-yyyy")
'        DTPdelDate3.Value = Format(Now, "dd-mmm-yyyy")
'        DTPdelDate4.Value = Format(Now, "dd-mmm-yyyy")
'        DTPdelDate5.Value = Format(Now, "dd-mmm-yyyy")
'        txtDelQty1.text = 0
'        TxtDelQty2.text = 0
'        TxtDelQty3.text = 0
'        TxtDelQty4.text = 0
'        txtDelQty5.text = 0
'        txtNoofdays1.GetData  = 0: TxtNoofdays2.text = 0: TxtNoofdays3.text = 0: TxtNoofdays4.text = 0: TxtNoofdays5.text = 0
'    End If
'   GetData
End Sub
Public Sub TempSaveData()
    If gSubtype = "OS" Then gMaintype = "SL"
    If Val(TxtDelQty1.text) = 0 Then Exit Sub
    If gSubtype = "OS" Then
        CnnDatabase.Execute "Delete From " + mTempDelyAddon + " Where Code='" + FrmOrders.LblItemCode.Caption + "' And Sno = '" + FrmOrders.lblSno.Caption + "'"
    Else
        CnnDatabase.Execute "Delete From " + mTempDelyAddon + " Where Code='" + FrmIndentPR.cmbitemcode.text + "' And QtyEqsn = '" + FrmIndentPR.txtsno.text + "'"
    End If
    Dim rsAddon As New ADODB.Recordset, i As Integer
    With rsAddon
        .Open "Select * from " + mTempDelyAddon + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        For i = 1 To 5
        
        If Val(TxtDelQty1.text) <> 0 And i = 1 Then
            .AddNew
            NullValueChange rsAddon
            !QtyEqsn = "00001"
            !YearCode = gYearcode
            !Branch = gBranch
            If gSubtype = "OS" Then
                !MainType = "SL"
            Else
                If gSubtype = "MR" Then
                    !MainType = "IV"
                Else
                    !MainType = "PR"
                End If
            End If
            !SubType = gSubtype
            !Type = gType
            !Prefix = gPrefix
            !srl = gSrl
            If gSubtype = "OS" Then
                !Code = FrmOrders.LblItemCode.Caption
            Else
                !Code = FrmIndentPR.cmbitemcode.text
            End If
            !DlyDate = Format(DtpdelDate1.Value, "dd-mmm-yyyy")
            !Qty = Val(TxtDelQty1.text)
            !TouchValue = GetTouchValue
            !Authorise = "A00"
            !Authids = gUser
            !HWserial = gHWSerial
            !HWserial2 = gHWSerial
            !EnteredBy = gUser
            !ContainerNo = TxtCno1.text
            If gSubtype = "OS" Then
                !Sno = FrmOrders.lblSno.Caption
            Else
                !Sno = FrmIndentPR.txtsno.text
            End If
            .Update
        ElseIf Val(TxtDelQty2.text) <> 0 And i = 2 Then
            .AddNew
            NullValueChange rsAddon
            !QtyEqsn = "00002"
            !YearCode = gYearcode
            !Branch = gBranch
            !MainType = gMaintype
            !SubType = gSubtype
            !Type = gType
            !Prefix = gPrefix
            !srl = gSrl
            
            If gSubtype = "OS" Then
                !Code = FrmOrders.LblItemCode.Caption
            Else
                !Code = FrmIndentPR.cmbitemcode.text
            End If
            !DlyDate = Format(DTPdelDate2.Value, "dd-mmm-yyyy")
            !Qty = Val(TxtDelQty2.text)
            !TouchValue = GetTouchValue
            !Authorise = "A00"
            !Authids = gUser
            !HWserial = gHWSerial
            !HWserial2 = gHWSerial
            !EnteredBy = gUser
            !ContainerNo = TxtCno2.text
            If gSubtype = "OS" Then
                !Sno = FrmOrders.lblSno.Caption
            Else
                !Sno = FrmIndentPR.txtsno.text
            End If
            .Update
        ElseIf Val(TxtDelQty3.text) <> 0 And i = 3 Then
            .AddNew
            NullValueChange rsAddon
            !QtyEqsn = "00003"
            !YearCode = gYearcode
            !Branch = gBranch
            !MainType = gMaintype
            !SubType = gSubtype
            !Type = gType
            !Prefix = gPrefix
            !srl = gSrl
            If gSubtype = "OS" Then
                !Code = FrmOrders.LblItemCode.Caption
            Else
                !Code = FrmIndentPR.cmbitemcode.text
            End If
            !DlyDate = Format(DTPdelDate3.Value, "dd-mmm-yyyy")
            !Qty = Val(TxtDelQty3.text)
            !TouchValue = GetTouchValue
            !Authorise = "A00"
            !Authids = gUser
            !HWserial = gHWSerial
            !HWserial2 = gHWSerial
            !EnteredBy = gUser
            !ContainerNo = TxtCno3.text
            If gSubtype = "OS" Then
                !Sno = FrmOrders.lblSno.Caption
            Else
                !Sno = FrmIndentPR.txtsno.text
            End If
            .Update
        ElseIf Val(TxtDelQty4.text) <> 0 And i = 4 Then
            .AddNew
            NullValueChange rsAddon
            !QtyEqsn = "00004"
            !YearCode = gYearcode
            !Branch = gBranch
            !MainType = gMaintype
            !SubType = gSubtype
            !Type = gType
            !Prefix = gPrefix
            !srl = gSrl
            If gSubtype = "OS" Then
                !Code = FrmOrders.LblItemCode.Caption
            Else
                !Code = FrmIndentPR.cmbitemcode.text
            End If
            !DlyDate = Format(DTPdelDate4.Value, "dd-mmm-yyyy")
            !Qty = Val(TxtDelQty4.text)
            !TouchValue = GetTouchValue
            !Authorise = "A00"
            !Authids = gUser
            !HWserial = gHWSerial
            !HWserial2 = gHWSerial
            !EnteredBy = gUser
            !ContainerNo = TxtCno4.text
            If gSubtype = "OS" Then
                !Sno = FrmOrders.lblSno.Caption
            Else
                !Sno = FrmIndentPR.txtsno.text
            End If
            .Update
        ElseIf Val(TxtDelQty5.text) <> 0 And i = 5 Then
            .AddNew
            NullValueChange rsAddon
            !QtyEqsn = "00005"
            !YearCode = gYearcode
            !Branch = gBranch
            !MainType = gMaintype
            !SubType = gSubtype
            !Type = gType
            !Prefix = gPrefix
            !srl = gSrl
            If gSubtype = "OS" Then
                !Code = FrmOrders.LblItemCode.Caption
            Else
                !Code = FrmIndentPR.cmbitemcode.text
            End If
            !DlyDate = Format(DTPdelDate5.Value, "dd-mmm-yyyy")
            !Qty = Val(TxtDelQty5.text)
            !TouchValue = GetTouchValue
            !Authorise = "A00"
            !Authids = gUser
            !HWserial = gHWSerial
            !HWserial2 = gHWSerial
            !EnteredBy = gUser
            !ContainerNo = TxtCno5.text
            If gSubtype = "OS" Then
                !Sno = FrmOrders.lblSno.Caption
            Else
                !Sno = FrmIndentPR.txtsno.text
            End If
            .Update
        End If
        Next
        .Close
    End With
End Sub

Public Sub SaveData(mYearCode As String, mMainType As String, msubtype As String, mtype As String, mprefix As String, msrl As String, mTouchValue As Currency, mDocDate As String)
    If UCase(gEntrymode) = "EDIT" Then CnnDatabase.Execute "Delete From Dlyschedule where Yearcode='" + mYearCode + "' and branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
    CnnDatabase.Execute "update " + mTempDelyAddon + " set yearcode='" + mYearCode + "',branch='" + gBranch + "',type='" + mtype + "',prefix='" + mprefix + "',srl='" + msrl + "',docdate='" + Format(mDocDate, "mm/dd/yyyy") + "',touchvalue=" + CStr(mTouchValue)
    'CnnDatabase.Execute "Insert Into Dlyschedule select * from " + mTempDelyAddon
End Sub



Private Sub txtDelQty1_LostFocus()
    If gSubtype = "OS" Then
        If Val(TxtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(TxtDelQty5.text) > Val(FrmOrders.LblPending.Caption) Then
            MsgBox "Entered Qty is grater than Main Qty, Please change qty", vbOKOnly + vbInformation
            'txtDelQty1.SetFocus
            Exit Sub
        End If
    Else
        If Val(TxtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(TxtDelQty5.text) > Val(FrmIndentPR.txtqty.text) Then
            MsgBox "Entered Qty is grater than Main Qty, Please change qty", vbOKOnly + vbInformation
            TxtDelQty1.SetFocus
            Exit Sub
        End If
    End If
    
    If Val(TxtMtrqty1.text) = 0 Then Call FrmOrders.allocation.UnitConvertion(FrmOrders.LblItemCode.Caption, gType, "", "", FrmOrders.lblSno.Caption, TxtDelQty1, TxtMtrqty1, FrmOrders.LblFirstUnit.Caption, FrmOrders.LblsecondUnit.Caption, FrmOrders.mTempAlloc, True)
End Sub

Private Sub TxtDelQty2_LostFocus()
    If gSubtype = "OS" Then
        If Val(TxtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(TxtDelQty5.text) > Val(FrmOrders.LblPending.Caption) Then
            MsgBox "Entered Qty is grater than Main Qty, Please change qty", vbOKOnly + vbInformation
            'TxtDelQty2.SetFocus
            Exit Sub
        End If
    Else
        If Val(TxtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(TxtDelQty5.text) > Val(FrmIndentPR.txtqty.text) Then
            MsgBox "Entered Qty is grater than Main Qty, Please change qty", vbOKOnly + vbInformation
            TxtDelQty2.SetFocus
            Exit Sub
        End If
    End If
    If Val(TxtMtrqty2.text) = 0 Then Call FrmOrders.allocation.UnitConvertion(FrmOrders.LblItemCode.Caption, gType, "", "", FrmOrders.lblSno.Caption, TxtDelQty2, TxtMtrqty2, FrmOrders.LblFirstUnit.Caption, FrmOrders.LblsecondUnit.Caption, FrmOrders.mTempAlloc, True)
End Sub

Private Sub TxtDelQty3_LostFocus()
    If gSubtype = "OS" Then
        If Val(TxtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(TxtDelQty5.text) > Val(FrmOrders.LblPending.Caption) Then
            MsgBox "Entered Qty is grater than Main Qty, Please change qty", vbOKOnly + vbInformation
            'TxtDelQty3.SetFocus
            Exit Sub
        End If
    Else
        If Val(TxtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(TxtDelQty5.text) > Val(FrmIndentPR.txtqty.text) Then
            MsgBox "Entered Qty is grater than Main Qty, Please change qty", vbOKOnly + vbInformation
            TxtDelQty3.SetFocus
            Exit Sub
        End If
    End If
    If Val(TxtMtrqty3.text) = 0 Then Call FrmOrders.allocation.UnitConvertion(FrmOrders.LblItemCode.Caption, gType, "", "", FrmOrders.lblSno.Caption, TxtDelQty3, TxtMtrqty3, FrmOrders.LblFirstUnit.Caption, FrmOrders.LblsecondUnit.Caption, FrmOrders.mTempAlloc, True)
End Sub

Private Sub TxtDelQty4_LostFocus()
    If gSubtype = "OS" Then
        If Val(TxtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(TxtDelQty5.text) > Val(FrmOrders.LblPending.Caption) Then
            MsgBox "Entered Qty is grater than Main Qty, Please change qty", vbOKOnly + vbInformation
            'TxtDelQty4.SetFocus
            Exit Sub
        End If
    Else
        If Val(TxtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(TxtDelQty5.text) > Val(FrmIndentPR.txtqty.text) Then
            MsgBox "Entered Qty is grater than Main Qty, Please change qty", vbOKOnly + vbInformation
            TxtDelQty4.SetFocus
            Exit Sub
        End If
    End If
    If Val(TxtMtrqty3.text) = 0 Then Call FrmOrders.allocation.UnitConvertion(FrmOrders.LblItemCode.Caption, gType, "", "", FrmOrders.lblSno.Caption, TxtDelQty3, TxtMtrqty3, FrmOrders.LblFirstUnit.Caption, FrmOrders.LblsecondUnit.Caption, FrmOrders.mTempAlloc, True)
End Sub
Private Sub txtDelQty5_LostFocus()
    If gSubtype = "OS" Then
        If Val(TxtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(TxtDelQty5.text) > Val(FrmOrders.LblPending.Caption) Then
            MsgBox "Entered Qty is grater than Main Qty, Please change qty", vbOKOnly + vbInformation
            'txtDelQty5.SetFocus
            Exit Sub
        End If
    Else
        If Val(TxtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(TxtDelQty5.text) > Val(FrmIndentPR.txtqty.text) Then
            MsgBox "Entered Qty is grater than Main Qty, Please change qty", vbOKOnly + vbInformation
            TxtDelQty5.SetFocus
            Exit Sub
        End If
    End If
    If Val(TxtMtrqty5.text) = 0 Then Call FrmOrders.allocation.UnitConvertion(FrmOrders.LblItemCode.Caption, gType, "", "", FrmOrders.lblSno.Caption, TxtDelQty5, TxtMtrqty5, FrmOrders.LblFirstUnit.Caption, FrmOrders.LblsecondUnit.Caption, FrmOrders.mTempAlloc, True)
End Sub

Private Sub TxtMtrqty1_LostFocus()
    If Val(TxtDelQty1.text) = 0 Then Call FrmOrders.allocation.UnitConvertion(FrmOrders.LblItemCode.Caption, gType, "", "", FrmOrders.lblSno.Caption, TxtDelQty1, TxtMtrqty1, FrmOrders.LblFirstUnit.Caption, FrmOrders.LblsecondUnit.Caption, FrmOrders.mTempAlloc, True)
End Sub

Private Sub TxtMtrqty2_LostFocus()
    If Val(TxtDelQty2.text) = 0 Then Call FrmOrders.allocation.UnitConvertion(FrmOrders.LblItemCode.Caption, gType, "", "", FrmOrders.lblSno.Caption, TxtDelQty2, TxtMtrqty2, FrmOrders.LblFirstUnit.Caption, FrmOrders.LblsecondUnit.Caption, FrmOrders.mTempAlloc, True)
End Sub

Private Sub TxtMtrqty3_LostFocus()
    If Val(TxtDelQty3.text) = 0 Then Call FrmOrders.allocation.UnitConvertion(FrmOrders.LblItemCode.Caption, gType, "", "", FrmOrders.lblSno.Caption, TxtDelQty3, TxtMtrqty3, FrmOrders.LblFirstUnit.Caption, FrmOrders.LblsecondUnit.Caption, FrmOrders.mTempAlloc, True)
End Sub

Private Sub TxtMtrqty4_LostFocus()
    If Val(TxtDelQty4.text) = 0 Then Call FrmOrders.allocation.UnitConvertion(FrmOrders.LblItemCode.Caption, gType, "", "", FrmOrders.lblSno.Caption, TxtDelQty4, TxtMtrqty4, FrmOrders.LblFirstUnit.Caption, FrmOrders.LblsecondUnit.Caption, FrmOrders.mTempAlloc, True)
End Sub

Private Sub TxtMtrqty5_LostFocus()
    If Val(TxtDelQty5.text) = 0 Then Call FrmOrders.allocation.UnitConvertion(FrmOrders.LblItemCode.Caption, gType, "", "", FrmOrders.lblSno.Caption, TxtDelQty5, TxtMtrqty5, FrmOrders.LblFirstUnit.Caption, FrmOrders.LblsecondUnit.Caption, FrmOrders.mTempAlloc, True)
End Sub

Private Sub txtNoofdays1_LostFocus()
    If Val(txtNoofdays1.text) <> 0 Or Val(TxtDelQty1.text) = 0 Then
        If gSubtype = "OS" Then
            DtpdelDate1.Value = DateAdd("D", Val(txtNoofdays1.text), FrmOrders.lbldate.Caption)
        Else
            DtpdelDate1.Value = DateAdd("D", Val(txtNoofdays1.text), DtpdelDate1.Value)
        End If
    End If
End Sub
Private Sub TxtNoofdays2_LostFocus()
    If Val(TxtNoofdays2.text) <> 0 Or Val(TxtDelQty2.text) = 0 Then
        If gSubtype = "OS" Then
            DTPdelDate2.Value = DateAdd("D", Val(TxtNoofdays2.text), FrmOrders.lbldate.Caption)
        Else
            DTPdelDate2.Value = DateAdd("D", Val(TxtNoofdays2.text), DtpdelDate1.Value)
        End If
    End If
End Sub
Private Sub TxtNoofdays3_LostFocus()
    If Val(TxtNoofdays3.text) <> 0 Or Val(TxtDelQty3.text) = 0 Then
        If gSubtype = "OS" Then
            DTPdelDate3.Value = DateAdd("D", Val(TxtNoofdays3.text), FrmOrders.lbldate.Caption)
        Else
            DTPdelDate3.Value = DateAdd("D", Val(TxtNoofdays3.text), DTPdelDate2.Value)
        End If
    End If
End Sub
Private Sub TxtNoofdays4_LostFocus()
    If Val(TxtNoofdays4.text) <> 0 Or Val(TxtDelQty4.text) = 0 Then
        If gSubtype = "OS" Then
            DTPdelDate4.Value = DateAdd("D", Val(TxtNoofdays4.text), FrmOrders.lbldate.Caption)
        Else
            DTPdelDate4.Value = DateAdd("D", Val(TxtNoofdays4.text), DTPdelDate3.Value)
        End If
    End If
End Sub
Private Sub TxtNoofdays5_LostFocus()
    If Val(TxtNoofdays5.text) <> 0 Or Val(TxtDelQty5.text) = 0 Then
        If gSubtype = "OS" Then
            DTPdelDate5.Value = DateAdd("D", Val(TxtNoofdays5.text), FrmOrders.lbldate.Caption)
        Else
            DTPdelDate5.Value = DateAdd("D", Val(TxtNoofdays5.text), DTPdelDate4.Value)
        End If
    End If
End Sub
Public Sub GetData()
    Dim rsAddon As New ADODB.Recordset
    With rsAddon
        If gSubtype = "OS" Then
            .Open "Select * from " + mTempDelyAddon + " where Code='" + FrmOrders.LblItemCode.Caption + "' And Sno = '" + FrmOrders.lblSno.Caption + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        Else
            .Open "Select * from " + mTempDelyAddon + " where Code='" + FrmIndentPR.cmbitemcode.text + "' And QtyEqsn = '" + FrmIndentPR.txtsno.text + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        End If
         If .EOF = False Then
            Dim i As Integer
            i = 1
            Do While rsAddon.EOF <> True
                If Val(rsAddon!Qty) <> 0 And i = 1 Then
                    DtpdelDate1.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    TxtDelQty1.text = Val(rsAddon!Qty)
                    If gSubtype = "OS" Then
                        txtNoofdays1.text = DateDiff("D", Format(FrmOrders.lbldate.Caption, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                        TxtCno1.text = rsAddon!ContainerNo
                    Else
                        txtNoofdays1.text = DateDiff("D", Format(FrmIndentPR.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                    End If
                ElseIf Val(rsAddon!Qty) <> 0 And i = 2 Then
                    DTPdelDate2.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    TxtDelQty2.text = Val(rsAddon!Qty)
                    If gSubtype = "OS" Then
                        TxtNoofdays2.text = DateDiff("D", Format(FrmOrders.lbldate.Caption, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                        TxtCno2.text = rsAddon!ContainerNo
                    Else
                        TxtNoofdays2.text = DateDiff("D", Format(FrmIndentPR.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                    End If
                ElseIf Val(rsAddon!Qty) <> 0 And i = 3 Then
                    DTPdelDate3.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    TxtDelQty3.text = Val(rsAddon!Qty)
                    If gSubtype = "OS" Then
                        TxtNoofdays3.text = DateDiff("D", Format(FrmOrders.lbldate.Caption, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                        TxtCno3.text = rsAddon!ContainerNo
                    Else
                        TxtNoofdays3.text = DateDiff("D", Format(FrmIndentPR.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                    End If
                ElseIf Val(rsAddon!Qty) <> 0 And i = 4 Then
                    DTPdelDate4.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    TxtDelQty4.text = Val(rsAddon!Qty)
                    If gSubtype = "OS" Then
                        TxtNoofdays4.text = DateDiff("D", Format(FrmOrders.lbldate.Caption, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                        TxtCno4.text = rsAddon!ContainerNo
                    Else
                        TxtNoofdays4.text = DateDiff("D", Format(FrmIndentPR.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                    End If
                ElseIf Val(rsAddon!Qty) <> 0 And i = 5 Then
                    DTPdelDate5.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    TxtDelQty5.text = Val(rsAddon!Qty)
                    If gSubtype = "OS" Then
                        TxtNoofdays5.text = DateDiff("D", Format(FrmOrders.lbldate.Caption, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                        TxtCno5.text = rsAddon!ContainerNo
                    Else
                        TxtNoofdays5.text = DateDiff("D", Format(FrmIndentPR.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                    End If
                End If
                i = i + 1
                rsAddon.MoveNext
            Loop
        Else
                DtpdelDate1.Value = Format(Now, "dd-mmm-yyyy")
                TxtDelQty1.text = 0
                txtNoofdays1.text = 0
                DTPdelDate2.Value = Format(Now, "dd-mmm-yyyy")
                TxtDelQty2.text = 0
                TxtNoofdays2.text = 0
                DTPdelDate3.Value = Format(Now, "dd-mmm-yyyy")
                TxtDelQty3.text = 0
                TxtNoofdays3.text = 0
                DTPdelDate4.Value = Format(Now, "dd-mmm-yyyy")
                TxtDelQty4.text = 0
                TxtNoofdays4.text = 0
                DTPdelDate5.Value = Format(Now, "dd-mmm-yyyy")
                TxtDelQty5.text = 0
                TxtNoofdays5.text = 0
                TxtCno1.text = ""
                TxtCno2.text = ""
                TxtCno3.text = ""
                TxtCno4.text = ""
                TxtCno5.text = ""
        End If
        .Close
    End With
End Sub

Public Sub EditData()
    Dim rsAddon As New ADODB.Recordset
    With rsAddon
        If gSubtype = "OS" Then
            .Open "Select * from DlySchedule where Branch = '" + gBranch + "' And YearCode='" + gYearcode + "' And Type = '" + gType + "' And Prefix = '" + gPrefix + "' And Srl = '" + gSrl + "' And Code='" + FrmOrders.LblItemCode.Caption + "' And SNo ='" + FrmOrders.lblSno.Caption + "' ", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        Else
            .Open "Select * from " + mTempDelyAddon + " where Code='" + FrmIndentPR.cmbitemcode.text + "' And QtyEqsn = '" + FrmIndentPR.txtsno.text + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        End If
        If .EOF = False Then
            Dim i As Integer
            i = 1
            Do While rsAddon.EOF <> True
                If Val(rsAddon!Qty) <> 0 And i = 1 Then
                    DtpdelDate1.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    TxtDelQty1.GetData Val(rsAddon!Qty)
                    If gSubtype = "OS" Then
                        txtNoofdays1.text = DateDiff("D", Format(FrmOrders.lbldate.Caption, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                        TxtCno1.text = rsAddon!ContainerNo
                    Else
                        txtNoofdays1.text = DateDiff("D", Format(FrmIndentPR.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                    End If
                ElseIf Val(rsAddon!Qty) <> 0 And i = 2 Then
                    DTPdelDate2.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    TxtDelQty2.GetData Val(rsAddon!Qty)
                    If gSubtype = "OS" Then
                        TxtNoofdays2.text = DateDiff("D", Format(FrmOrders.lbldate.Caption, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                        TxtCno2.text = rsAddon!ContainerNo
                    Else
                        TxtNoofdays2.text = DateDiff("D", Format(FrmIndentPR.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                    End If
                ElseIf Val(rsAddon!Qty) <> 0 And i = 3 Then
                    DTPdelDate3.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    TxtDelQty3.GetData Val(rsAddon!Qty)
                    If gSubtype = "OS" Then
                        TxtNoofdays3.text = DateDiff("D", Format(FrmOrders.lbldate.Caption, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                        TxtCno3.text = rsAddon!ContainerNo
                    Else
                        TxtNoofdays3.text = DateDiff("D", Format(FrmIndentPR.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                    End If
                ElseIf Val(rsAddon!Qty) <> 0 And i = 4 Then
                    DTPdelDate4.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    TxtDelQty4.GetData Val(rsAddon!Qty)
                    If gSubtype = "OS" Then
                        TxtNoofdays4.text = DateDiff("D", Format(FrmOrders.lbldate.Caption, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                        TxtCno4.text = rsAddon!ContainerNo
                    Else
                        TxtNoofdays4.text = DateDiff("D", Format(FrmIndentPR.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                    End If
                ElseIf Val(rsAddon!Qty) <> 0 And i = 5 Then
                    DTPdelDate5.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    TxtDelQty5.GetData Val(rsAddon!Qty)
                    If gSubtype = "OS" Then
                        TxtNoofdays5.text = DateDiff("D", Format(FrmOrders.lbldate.Caption, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                        TxtCno5.text = rsAddon!ContainerNo
                    Else
                        TxtNoofdays5.text = DateDiff("D", Format(FrmIndentPR.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                    End If
                End If
                i = i + 1
                rsAddon.MoveNext
            Loop
        Else
                DtpdelDate1.Value = Format(Now, "dd-mmm-yyyy")
                TxtDelQty1.text = 0
                txtNoofdays1.text = 0
                DTPdelDate2.Value = Format(Now, "dd-mmm-yyyy")
                TxtDelQty2.text = 0
                TxtNoofdays2.text = 0
                DTPdelDate3.Value = Format(Now, "dd-mmm-yyyy")
                TxtDelQty3.text = 0
                TxtNoofdays3.text = 0
                DTPdelDate4.Value = Format(Now, "dd-mmm-yyyy")
                TxtDelQty4.text = 0
                TxtNoofdays4.text = 0
                DTPdelDate5.Value = Format(Now, "dd-mmm-yyyy")
                TxtDelQty5.text = 0
                TxtNoofdays5.text = 0
                TxtCno1.text = ""
                TxtCno2.text = ""
                TxtCno3.text = ""
                TxtCno4.text = ""
                TxtCno5.text = ""
                
        End If
        .Close
    End With
End Sub


