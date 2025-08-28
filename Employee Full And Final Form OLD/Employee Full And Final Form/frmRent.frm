VERSION 5.00
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form frmRent 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "House Rent"
   ClientHeight    =   4155
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   6870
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
   ScaleHeight     =   4155
   ScaleWidth      =   6870
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox TxtJun 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1440
      TabIndex        =   2
      Top             =   1320
      Width           =   1575
   End
   Begin VB.TextBox txtmar 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   5040
      TabIndex        =   11
      Top             =   2760
      Width           =   1575
   End
   Begin VB.TextBox txtFeb 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   5040
      TabIndex        =   10
      Top             =   2280
      Width           =   1575
   End
   Begin VB.TextBox txtJan 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   5040
      TabIndex        =   9
      Top             =   1800
      Width           =   1575
   End
   Begin VB.TextBox txtDec 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   5040
      TabIndex        =   8
      Top             =   1320
      Width           =   1575
   End
   Begin VB.TextBox txtNov 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   5040
      TabIndex        =   7
      Top             =   840
      Width           =   1575
   End
   Begin VB.TextBox txtOct 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   5040
      TabIndex        =   6
      Top             =   360
      Width           =   1575
   End
   Begin VB.TextBox TxtSep 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1440
      TabIndex        =   5
      Top             =   2760
      Width           =   1575
   End
   Begin VB.TextBox txtAug 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1440
      TabIndex        =   4
      Top             =   2280
      Width           =   1575
   End
   Begin VB.TextBox txtJul 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1440
      TabIndex        =   3
      Top             =   1800
      Width           =   1575
   End
   Begin VB.TextBox TxtMay 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1440
      TabIndex        =   1
      Top             =   840
      Width           =   1575
   End
   Begin VB.TextBox txtApr 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1440
      TabIndex        =   0
      Top             =   360
      Width           =   1575
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   5430
      TabIndex        =   13
      Top             =   3600
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "frmRent.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1312676
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   4320
      TabIndex        =   12
      Top             =   3600
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "frmRent.frx":055A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1312676
   End
   Begin VB.Label LBLTOTAL 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1320
      TabIndex        =   27
      Top             =   3705
      Width           =   1695
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Total :"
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
      Left            =   120
      TabIndex        =   26
      Top             =   3705
      Width           =   975
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "MARCH"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   255
      Left            =   3360
      TabIndex        =   25
      Top             =   2760
      Width           =   1335
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "FEBRUARY"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   255
      Left            =   3360
      TabIndex        =   24
      Top             =   2280
      Width           =   1335
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "JANUARY"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   255
      Left            =   3360
      TabIndex        =   23
      Top             =   1800
      Width           =   1335
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "DECEMBER"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   255
      Left            =   3360
      TabIndex        =   22
      Top             =   1320
      Width           =   1335
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "NOVEMBER"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   255
      Left            =   3360
      TabIndex        =   21
      Top             =   840
      Width           =   1335
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "OCTOBER"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   255
      Left            =   3360
      TabIndex        =   20
      Top             =   360
      Width           =   1335
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "SEPTEMBER"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   255
      Left            =   120
      TabIndex        =   19
      Top             =   2760
      Width           =   1335
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "AUGUST"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   255
      Left            =   120
      TabIndex        =   18
      Top             =   2280
      Width           =   1335
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "JULY"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   255
      Left            =   120
      TabIndex        =   17
      Top             =   1800
      Width           =   1335
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "JUNE"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   255
      Left            =   120
      TabIndex        =   16
      Top             =   1320
      Width           =   1335
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "MAY"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   255
      Left            =   120
      TabIndex        =   15
      Top             =   840
      Width           =   1335
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "APRIL"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   255
      Left            =   120
      TabIndex        =   14
      Top             =   360
      Width           =   1335
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   8640
      Y1              =   3480
      Y2              =   3480
   End
End
Attribute VB_Name = "frmRent"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdcancel_Click()
    Me.Tag = ""
    Unload Me
End Sub

Private Sub cmdSave_Click()
    Me.Tag = "OK"
    tempsavedata
    Me.Hide
End Sub

Public Function tempsavedata()
    If LBLTOTAL.Caption <> 0 Then
        cnndatabase.Execute "Delete from " + FrmForm16.mTempHouseRentEmp + " Where branch = '" + FrmForm16.CmbBranch.text + "' And Empid = '" + Right(FrmForm16.CmbParty.text, 6) + "'"
        Dim mRs As New ADODB.Recordset
        OpenRsAdd mRs, FrmForm16.mTempHouseRentEmp, ""
        Dim mAc As String
        mAc = FrmForm16.CmbPerd.text
        With mRs
            .AddNew
            NullValueChange mRs
            !EmpID = Right(FrmForm16.CmbParty.text, 6)
            !Branch = FrmForm16.CmbBranch.text
            !AccPerd = mAc
            !April = Val(txtApr.text)
            !May = Val(TxtMay.text)
            !June = Val(TxtJun.text)
            !July = Val(txtJul.text)
            !August = Val(txtAug.text)
            !September = Val(TxtSep.text)
            !October = Val(txtOct.text)
            !November = Val(txtNov.text)
            !December = Val(txtDec.text)
            !January = Val(txtJan.text)
            !February = Val(txtFeb.text)
            !March = Val(txtmar.text)
            .Update
            .Close
        End With
    End If
End Function

Public Function OpenRsAdd(ByVal xRs As ADODB.Recordset, ByVal xdatabase As String, ByVal xSqlstr As String)
    xRs.CursorLocation = adUseClient
    xRs.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xdatabase + " where 1=2"), cnndatabase, adOpenDynamic, adLockOptimistic, adCmdText
End Function
Public Function NullValueChange(xdatabase As ADODB.Recordset)
    Dim i As Integer, mTouchValue As Double
    mTouchValue = Format(Now, "YYYYMMDDHHMM")
    For i = 1 To xdatabase.Fields.Count - 1
        If xdatabase.Fields(i).Type = 200 Then 'varchar
            xdatabase.Fields(i) = ""
        ElseIf xdatabase.Fields(i).Type = 6 Then 'money
            xdatabase.Fields(i) = 0
        ElseIf xdatabase.Fields(i).Type = 5 Then 'float
            xdatabase.Fields(i) = 0
        ElseIf xdatabase.Fields(i).Type = 3 Then 'int
            xdatabase.Fields(i) = 0
        ElseIf xdatabase.Fields(i).Type = 135 Then 'datetime
            xdatabase.Fields(i) = "01/01/1900"
        ElseIf xdatabase.Fields(i).Type = 131 Then 'numeric
            xdatabase.Fields(i) = 0
        ElseIf xdatabase.Fields(i).Type = 201 Then 'text
            xdatabase.Fields(i) = ""
        ElseIf xdatabase.Fields(i).Type = 11 Then 'bit
            xdatabase.Fields(i) = 0
        ElseIf xdatabase.Fields(i).Type = 2 Then 'smallint
            xdatabase.Fields(i) = 0
        ElseIf xdatabase.Fields(i).Type = 17 Then 'tinyint
            xdatabase.Fields(i) = 0
        End If
        
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL" Then xdatabase.Fields(i).Value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL2" Then xdatabase.Fields(i).Value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "AUTHIDS" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "AUTHORISE" Then xdatabase.Fields(i).Value = "A00"
        If UCase(xdatabase.Fields(i).Name) = "ENTEREDBY" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "BRANCH" Then xdatabase.Fields(i).Value = gBranch
        If UCase(xdatabase.Fields(i).Name) = "TOUCHVALUE" Then xdatabase.Fields(i).Value = mTouchValue
    Next
End Function

Public Sub txtApr_Change()
    LBLTOTAL.Caption = Val(txtApr.text) + Val(TxtMay.text) + Val(TxtJun.text) + Val(txtJul.text) + Val(txtAug.text) + Val(TxtSep.text) + Val(txtOct.text) + Val(txtNov.text) + Val(txtDec.text) + Val(txtJan.text) + Val(txtFeb.text) + Val(txtmar.text)
End Sub

Private Sub txtAug_Change()
    LBLTOTAL.Caption = Val(txtApr.text) + Val(TxtMay.text) + Val(TxtJun.text) + Val(txtJul.text) + Val(txtAug.text) + Val(TxtSep.text) + Val(txtOct.text) + Val(txtNov.text) + Val(txtDec.text) + Val(txtJan.text) + Val(txtFeb.text) + Val(txtmar.text)

End Sub

Private Sub txtDec_Change()
    LBLTOTAL.Caption = Val(txtApr.text) + Val(TxtMay.text) + Val(TxtJun.text) + Val(txtJul.text) + Val(txtAug.text) + Val(TxtSep.text) + Val(txtOct.text) + Val(txtNov.text) + Val(txtDec.text) + Val(txtJan.text) + Val(txtFeb.text) + Val(txtmar.text)

End Sub

Private Sub txtFeb_Change()
    LBLTOTAL.Caption = Val(txtApr.text) + Val(TxtMay.text) + Val(TxtJun.text) + Val(txtJul.text) + Val(txtAug.text) + Val(TxtSep.text) + Val(txtOct.text) + Val(txtNov.text) + Val(txtDec.text) + Val(txtJan.text) + Val(txtFeb.text) + Val(txtmar.text)

End Sub

Private Sub txtJan_Change()
    LBLTOTAL.Caption = Val(txtApr.text) + Val(TxtMay.text) + Val(TxtJun.text) + Val(txtJul.text) + Val(txtAug.text) + Val(TxtSep.text) + Val(txtOct.text) + Val(txtNov.text) + Val(txtDec.text) + Val(txtJan.text) + Val(txtFeb.text) + Val(txtmar.text)

End Sub

Private Sub txtJul_Change()
    LBLTOTAL.Caption = Val(txtApr.text) + Val(TxtMay.text) + Val(TxtJun.text) + Val(txtJul.text) + Val(txtAug.text) + Val(TxtSep.text) + Val(txtOct.text) + Val(txtNov.text) + Val(txtDec.text) + Val(txtJan.text) + Val(txtFeb.text) + Val(txtmar.text)

End Sub

Private Sub TxtJun_Change()
    LBLTOTAL.Caption = Val(txtApr.text) + Val(TxtMay.text) + Val(TxtJun.text) + Val(txtJul.text) + Val(txtAug.text) + Val(TxtSep.text) + Val(txtOct.text) + Val(txtNov.text) + Val(txtDec.text) + Val(txtJan.text) + Val(txtFeb.text) + Val(txtmar.text)
End Sub

Private Sub txtmar_Change()
    LBLTOTAL.Caption = Val(txtApr.text) + Val(TxtMay.text) + Val(TxtJun.text) + Val(txtJul.text) + Val(txtAug.text) + Val(TxtSep.text) + Val(txtOct.text) + Val(txtNov.text) + Val(txtDec.text) + Val(txtJan.text) + Val(txtFeb.text) + Val(txtmar.text)

End Sub

Private Sub TxtMay_Change()
    LBLTOTAL.Caption = Val(txtApr.text) + Val(TxtMay.text) + Val(TxtJun.text) + Val(TxtJun.text) + Val(txtJul.text) + Val(txtAug.text) + Val(TxtSep.text) + Val(txtOct.text) + Val(txtNov.text) + Val(txtDec.text) + Val(txtJan.text) + Val(txtFeb.text) + Val(txtmar.text)
End Sub

Private Sub txtNov_Change()
    LBLTOTAL.Caption = Val(txtApr.text) + Val(TxtMay.text) + Val(TxtJun.text) + Val(txtJul.text) + Val(txtAug.text) + Val(TxtSep.text) + Val(txtOct.text) + Val(txtNov.text) + Val(txtDec.text) + Val(txtJan.text) + Val(txtFeb.text) + Val(txtmar.text)

End Sub

Private Sub txtOct_Change()
    LBLTOTAL.Caption = Val(txtApr.text) + Val(TxtMay.text) + Val(TxtJun.text) + Val(txtJul.text) + Val(txtAug.text) + Val(TxtSep.text) + Val(txtOct.text) + Val(txtNov.text) + Val(txtDec.text) + Val(txtJan.text) + Val(txtFeb.text) + Val(txtmar.text)

End Sub

Private Sub TxtSep_Change()
    LBLTOTAL.Caption = Val(txtApr.text) + Val(TxtMay.text) + Val(TxtJun.text) + Val(txtJul.text) + Val(txtAug.text) + Val(TxtSep.text) + Val(txtOct.text) + Val(txtNov.text) + Val(txtDec.text) + Val(txtJan.text) + Val(txtFeb.text) + Val(txtmar.text)

End Sub
