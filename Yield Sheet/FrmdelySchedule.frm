VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmDelySchedule 
   Appearance      =   0  'Flat
   BackColor       =   &H80000004&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   3975
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   3735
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
   ScaleWidth      =   3735
   Begin VB.TextBox txtDelQty5 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2520
      TabIndex        =   15
      Top             =   2880
      Width           =   1095
   End
   Begin VB.TextBox TxtDelQty4 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2520
      TabIndex        =   12
      Top             =   2400
      Width           =   1095
   End
   Begin VB.TextBox TxtNoofdays5 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   120
      TabIndex        =   13
      Top             =   2880
      Width           =   615
   End
   Begin VB.TextBox TxtNoofdays4 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   120
      TabIndex        =   10
      Top             =   2400
      Width           =   615
   End
   Begin VB.TextBox TxtDelQty3 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2520
      TabIndex        =   9
      Top             =   1920
      Width           =   1095
   End
   Begin VB.TextBox TxtNoofdays3 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   120
      TabIndex        =   7
      Top             =   1920
      Width           =   615
   End
   Begin VB.TextBox TxtDelQty2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2520
      TabIndex        =   6
      Top             =   1440
      Width           =   1095
   End
   Begin VB.TextBox TxtNoofdays2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   120
      TabIndex        =   4
      Top             =   1440
      Width           =   615
   End
   Begin VB.TextBox txtDelQty1 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2520
      TabIndex        =   3
      Top             =   960
      Width           =   1095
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
      Format          =   97779713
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
      Left            =   2550
      TabIndex        =   19
      Top             =   3450
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmdelySchedule.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   4917046
   End
   Begin XButtons.XButton cmdAccept 
      Height          =   465
      Left            =   1440
      TabIndex        =   16
      Top             =   3450
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Accept"
      Picture         =   "FrmdelySchedule.frx":055A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   4917046
   End
   Begin XButtons.XButton cmdexit 
      Height          =   345
      Left            =   3360
      TabIndex        =   20
      Top             =   15
      Width           =   375
      _ExtentX        =   661
      _ExtentY        =   609
      ForeColor       =   0
      ImageLeft       =   2.533
      Picture         =   "FrmdelySchedule.frx":092C
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   4917046
   End
   Begin MSComCtl2.DTPicker DTPdelDate2 
      Height          =   375
      Left            =   960
      TabIndex        =   5
      Top             =   1440
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   97779713
      CurrentDate     =   41453
   End
   Begin MSComCtl2.DTPicker DTPdelDate3 
      Height          =   375
      Left            =   960
      TabIndex        =   8
      Top             =   1920
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   97779713
      CurrentDate     =   41453
   End
   Begin MSComCtl2.DTPicker DTPdelDate4 
      Height          =   375
      Left            =   960
      TabIndex        =   11
      Top             =   2400
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   97779713
      CurrentDate     =   41453
   End
   Begin MSComCtl2.DTPicker DTPdelDate5 
      Height          =   375
      Left            =   960
      TabIndex        =   14
      Top             =   2880
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   97779713
      CurrentDate     =   41453
   End
   Begin VB.Shape Shape2 
      BackStyle       =   1  'Opaque
      Height          =   615
      Left            =   -120
      Top             =   3360
      Width           =   5055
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
      TabIndex        =   21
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
      Width           =   4815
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
      TabIndex        =   18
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
      TabIndex        =   17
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
Attribute VB_Name = "FrmdelySchedule"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Public mTempDelyAddon As String, mYearCode As String, msubtype As String, mItemCode As String, mAllocWithUpdate As String
    Public mSno As String, mtype As String, mQty As Double, mqty2 As Currency, mAllocStr As String
    Public mUpdateQty As Currency, mUpdateQty2 As Currency
    Dim mRow As Integer, mFormOpen As Boolean

Private Sub cmdaccept_Click()
    If Val(txtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(txtDelQty5.text) > Val(FrmIndent.txtqty.text) Then
        MsgBox "Entered Qty is grater than Main Qty, Please change qty", vbOKOnly + vbInformation
        Exit Sub
    End If
    If Val(txtDelQty1.text) <> 0 Then TempSaveData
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
Private Sub cmdexit_Click()
    Unload Me
End Sub
Private Sub Form_Activate()
    CenterMe Me
    If UCase(gEntrymode) <> "ADD" Then GetData
End Sub
Private Sub Form_Load()
    If UCase(gEntrymode) = "ADD" Then
        DtpdelDate1.Value = Format(Now, "dd-mmm-yyyy")
        DTPdelDate2.Value = Format(Now, "dd-mmm-yyyy")
        DTPdelDate3.Value = Format(Now, "dd-mmm-yyyy")
        DTPdelDate4.Value = Format(Now, "dd-mmm-yyyy")
        DTPdelDate5.Value = Format(Now, "dd-mmm-yyyy")
        
    End If
End Sub

Public Sub TempSaveData()
    If Val(txtDelQty1.text) = 0 Then Exit Sub
    CnnDatabase.Execute "Delete From " + mTempDelyAddon + " Where Code='" + FrmIndent.cmbitemcode.text + "'"
    Dim rsAddon As New ADODB.Recordset, i As Integer
    With rsAddon
        .Open "Select * from " + mTempDelyAddon + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        For i = 1 To 5
        
        If Val(txtDelQty1.text) <> 0 And i = 1 Then
            .AddNew
            NullValueChange rsAddon
            !sno = "00001"
            !YearCode = gYearcode
            !Branch = gBranch
            If gSubtype = "MR" Then
                !MainType = "IV"
            Else
                !MainType = "PR"
            End If
            !SubType = gSubtype
            !Type = gType
            !Prefix = gType + "     "
            !srl = gSrl
            !Code = FrmIndent.cmbitemcode.text
            !DlyDate = Format(DtpdelDate1.Value, "dd-mmm-yyyy")
            !Qty = Val(txtDelQty1.text)
            !TouchValue = GetTouchValue
            !Authorise = "A00"
            !Authids = gUser
            !HWserial = gHWSerial
            !HWserial2 = gHWSerial
            !EnteredBy = gUser
            .Update
        ElseIf Val(TxtDelQty2.text) <> 0 And i = 2 Then
            .AddNew
            NullValueChange rsAddon
            !sno = "00002"
            !YearCode = gYearcode
            !Branch = gBranch
            !MainType = gMaintype
            !SubType = gSubtype
            !Type = gType
            !Prefix = gType + "     "
            !srl = gSrl
            !Code = FrmIndent.cmbitemcode.text
            !DlyDate = Format(DTPdelDate2.Value, "dd-mmm-yyyy")
            !Qty = Val(TxtDelQty2.text)
            !TouchValue = GetTouchValue
            !Authorise = "A00"
            !Authids = gUser
            !HWserial = gHWSerial
            !HWserial2 = gHWSerial
            !EnteredBy = gUser
            .Update
        ElseIf Val(TxtDelQty3.text) <> 0 And i = 3 Then
            .AddNew
            NullValueChange rsAddon
            !sno = "00003"
            !YearCode = gYearcode
            !Branch = gBranch
            !MainType = gMaintype
            !SubType = gSubtype
            !Type = gType
            !Prefix = gType + "     "
            !srl = gSrl
            !Code = FrmIndent.cmbitemcode.text
            
            !DlyDate = Format(DTPdelDate3.Value, "dd-mmm-yyyy")
            !Qty = Val(TxtDelQty3.text)
            !TouchValue = GetTouchValue
            !Authorise = "A00"
            !Authids = gUser
            !HWserial = gHWSerial
            !HWserial2 = gHWSerial
            !EnteredBy = gUser
            .Update
        ElseIf Val(TxtDelQty4.text) <> 0 And i = 4 Then
            .AddNew
            NullValueChange rsAddon
            !sno = "00004"
            !YearCode = gYearcode
            !Branch = gBranch
            !MainType = gMaintype
            !SubType = gSubtype
            !Type = gType
            !Prefix = gType + "     "
            !srl = gSrl
            !Code = FrmIndent.cmbitemcode.text
            
            !DlyDate = Format(DTPdelDate4.Value, "dd-mmm-yyyy")
            !Qty = Val(TxtDelQty4.text)
            !TouchValue = GetTouchValue
            !Authorise = "A00"
            !Authids = gUser
            !HWserial = gHWSerial
            !HWserial2 = gHWSerial
            !EnteredBy = gUser
            .Update
        ElseIf Val(txtDelQty5.text) <> 0 And i = 5 Then
            .AddNew
            NullValueChange rsAddon
            !sno = "00005"
            !YearCode = gYearcode
            !Branch = gBranch
            !MainType = gMaintype
            !SubType = gSubtype
            !Type = gType
            !Prefix = gType + "     "
            !srl = gSrl
            !Code = FrmIndent.cmbitemcode.text
            !DlyDate = Format(DTPdelDate5.Value, "dd-mmm-yyyy")
            !Qty = Val(txtDelQty5.text)
            !TouchValue = GetTouchValue
            !Authorise = "A00"
            !Authids = gUser
            !HWserial = gHWSerial
            !HWserial2 = gHWSerial
            !EnteredBy = gUser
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
    If Val(txtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(txtDelQty5.text) > Val(FrmIndent.txtqty.text) Then
        MsgBox "Entered Qty is grater than Main Qty, Please change qty", vbOKOnly + vbInformation
        txtDelQty1.SetFocus
        Exit Sub
    End If
End Sub

Private Sub TxtDelQty2_LostFocus()
    If Val(txtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(txtDelQty5.text) > Val(FrmIndent.txtqty.text) Then
        MsgBox "Entered Qty is grater than Main Qty, Please change qty", vbOKOnly + vbInformation
        TxtDelQty2.SetFocus
        Exit Sub
    End If
End Sub

Private Sub TxtDelQty3_LostFocus()
    If Val(txtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(txtDelQty5.text) > Val(FrmIndent.txtqty.text) Then
        MsgBox "Entered Qty is grater than Main Qty, Please change qty", vbOKOnly + vbInformation
        TxtDelQty3.SetFocus
        Exit Sub
    End If
End Sub

Private Sub TxtDelQty4_LostFocus()
    If Val(txtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(txtDelQty5.text) > Val(FrmIndent.txtqty.text) Then
        MsgBox "Entered Qty is grater than Main Qty, Please change qty", vbOKOnly + vbInformation
        TxtDelQty4.SetFocus
        Exit Sub
    End If
End Sub
Private Sub txtDelQty5_LostFocus()
    If Val(txtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(txtDelQty5.text) > Val(FrmIndent.txtqty.text) Then
        MsgBox "Entered Qty is grater than Main Qty, Please change qty", vbOKOnly + vbInformation
        txtDelQty5.SetFocus
        Exit Sub
    End If
End Sub
Private Sub txtNoofdays1_LostFocus()
    If Val(txtNoofdays1.text) <> 0 And Val(txtDelQty1.text) = 0 Then
        DtpdelDate1.Value = DateAdd("D", Val(txtNoofdays1.text), DtpdelDate1.Value)
    End If
End Sub
Private Sub TxtNoofdays2_LostFocus()
    If Val(TxtNoofdays2.text) <> 0 And Val(TxtDelQty2.text) = 0 Then
        DTPdelDate2.Value = DateAdd("D", Val(TxtNoofdays2.text), DtpdelDate1.Value)
    End If
End Sub
Private Sub TxtNoofdays3_LostFocus()
    If Val(TxtNoofdays3.text) <> 0 And Val(TxtDelQty3.text) = 0 Then
        DTPdelDate3.Value = DateAdd("D", Val(TxtNoofdays3.text), DTPdelDate2.Value)
    End If
End Sub
Private Sub TxtNoofdays4_LostFocus()
    If Val(TxtNoofdays4.text) <> 0 And Val(TxtDelQty4.text) = 0 Then
        DTPdelDate4.Value = DateAdd("D", Val(TxtNoofdays4.text), DTPdelDate3.Value)
    End If
End Sub
Private Sub TxtNoofdays5_LostFocus()
    If Val(TxtNoofdays5.text) <> 0 And Val(txtDelQty5.text) = 0 Then
        DTPdelDate5.Value = DateAdd("D", Val(TxtNoofdays5.text), DTPdelDate4.Value)
    End If
End Sub
Public Sub GetData()
    Dim rsAddon As New ADODB.Recordset
    With rsAddon
        .Open "select * from " + mTempDelyAddon + " where Code='" + FrmIndent.cmbitemcode.text + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
         If .EOF = False Then
            Dim i As Integer
            i = 1
            Do While rsAddon.EOF <> True
                If Val(rsAddon!Qty) <> 0 And i = 1 Then
                    DtpdelDate1.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    txtDelQty1.text = Val(rsAddon!Qty)
                    txtNoofdays1.text = DateDiff("D", Format(FrmIndent.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                ElseIf Val(rsAddon!Qty) <> 0 And i = 2 Then
                    DTPdelDate2.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    TxtDelQty2.text = Val(rsAddon!Qty)
                    TxtNoofdays2.text = DateDiff("D", Format(FrmIndent.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                ElseIf Val(rsAddon!Qty) <> 0 And i = 3 Then
                    DTPdelDate3.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    TxtDelQty3.text = Val(rsAddon!Qty)
                    TxtNoofdays3.text = DateDiff("D", Format(FrmIndent.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                ElseIf Val(rsAddon!Qty) <> 0 And i = 4 Then
                    DTPdelDate4.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    TxtDelQty4.text = Val(rsAddon!Qty)
                    TxtNoofdays4.text = DateDiff("D", Format(FrmIndent.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                ElseIf Val(rsAddon!Qty) <> 0 And i = 5 Then
                    DTPdelDate5.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    txtDelQty5.text = Val(rsAddon!Qty)
                    TxtNoofdays5.text = DateDiff("D", Format(FrmIndent.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                End If
                i = i + 1
                rsAddon.MoveNext
            Loop
        End If
        .Close
    End With
End Sub

