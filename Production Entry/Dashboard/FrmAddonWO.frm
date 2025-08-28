VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmAddonWO 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6240
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   7695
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
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6240
   ScaleWidth      =   7695
   Begin VB.TextBox F103 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   1920
      TabIndex        =   24
      Top             =   4800
      Width           =   1575
   End
   Begin VB.TextBox f102 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   5760
      TabIndex        =   23
      Top             =   4320
      Width           =   1575
   End
   Begin VB.TextBox f101 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   1920
      TabIndex        =   22
      Top             =   4320
      Width           =   1575
   End
   Begin VB.TextBox f100 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   5760
      TabIndex        =   21
      Top             =   3840
      Width           =   1575
   End
   Begin VB.TextBox f099 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   1920
      TabIndex        =   20
      Top             =   3840
      Width           =   1575
   End
   Begin VB.TextBox f098 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   5760
      TabIndex        =   19
      Top             =   3360
      Width           =   1575
   End
   Begin VB.TextBox F097 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   1920
      TabIndex        =   18
      Top             =   3360
      Width           =   1575
   End
   Begin VB.TextBox txtDescr 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   1095
      Left            =   1920
      MultiLine       =   -1  'True
      TabIndex        =   9
      Top             =   1920
      Width           =   4695
   End
   Begin VB.TextBox txtWonumber 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   375
      Left            =   1920
      TabIndex        =   0
      Top             =   1320
      Width           =   4695
   End
   Begin XButtons.XButton cmdAccept 
      Height          =   405
      Left            =   240
      TabIndex        =   1
      Tag             =   "PROD"
      Top             =   1320
      Width           =   1590
      _ExtentX        =   2805
      _ExtentY        =   714
      ForeColor       =   0
      Caption         =   "&Pick WO Sno"
      Picture         =   "FrmAddonWO.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2687828
   End
   Begin XButtons.XButton cmdcancel 
      Height          =   465
      Left            =   6360
      TabIndex        =   2
      Top             =   5655
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmAddonWO.frx":03D2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2687828
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   5280
      TabIndex        =   3
      Top             =   5655
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmAddonWO.frx":092C
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2687828
   End
   Begin MSComCtl2.DTPicker txtDateFrom 
      Height          =   375
      Left            =   840
      TabIndex        =   4
      Top             =   720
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
      Format          =   98566145
      CurrentDate     =   40985
   End
   Begin MSComCtl2.DTPicker txtDateTo 
      Height          =   375
      Left            =   2760
      TabIndex        =   5
      Top             =   720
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
      OLEDropMode     =   1
      Format          =   98566145
      CurrentDate     =   40985
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   735
      Left            =   0
      ScaleHeight     =   705
      ScaleWidth      =   7665
      TabIndex        =   8
      Top             =   5520
      Width           =   7695
   End
   Begin XButtons.XButton cmdexit 
      Height          =   495
      Left            =   7200
      TabIndex        =   25
      Top             =   0
      Width           =   495
      _ExtentX        =   900
      _ExtentY        =   873
      ForeColor       =   0
      ImageLeft       =   6.533
      Picture         =   "FrmAddonWO.frx":0E86
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2687828
   End
   Begin VB.Label lblAddonSrl 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "."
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
      Left            =   4920
      TabIndex        =   27
      Top             =   720
      Width           =   60
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Work Order Addon Update"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   10.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   120
      TabIndex        =   26
      Top             =   120
      Width           =   3255
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Remarks"
      Height          =   255
      Left            =   240
      TabIndex        =   17
      Top             =   4800
      Width           =   1455
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "RM Plan Date"
      Height          =   255
      Left            =   3960
      TabIndex        =   16
      Top             =   4320
      Width           =   1455
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "RM Status"
      Height          =   255
      Left            =   240
      TabIndex        =   15
      Top             =   4320
      Width           =   1455
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Cont/LCL"
      Height          =   255
      Left            =   3960
      TabIndex        =   14
      Top             =   3840
      Width           =   1455
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Process DB Mtr"
      Height          =   255
      Left            =   240
      TabIndex        =   13
      Top             =   3840
      Width           =   1455
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "LG Rolling 30 Kgs"
      Height          =   255
      Left            =   3960
      TabIndex        =   12
      Top             =   3360
      Width           =   1455
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "LG Rolling 75 Kgs"
      Height          =   255
      Left            =   240
      TabIndex        =   11
      Top             =   3360
      Width           =   1455
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Description"
      Height          =   255
      Left            =   240
      TabIndex        =   10
      Top             =   1920
      Width           =   1455
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "From"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   240
      TabIndex        =   7
      Top             =   720
      Width           =   615
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "To"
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
      TabIndex        =   6
      Top             =   720
      Width           =   255
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      Height          =   492
      Left            =   0
      Top             =   0
      Width           =   13692
   End
End
Attribute VB_Name = "FrmAddonWO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdaccept_Click()
    txtWonumber.text = ""
    With frmpickdata
            Dim MRit As New ADODB.Recordset, mWoNo As String
            .mRepStr = " from workorder as a" & _
                    " inner join itemmaster on itemmaster.code=a.code" & _
                    " Where A.Docdate between '" + Format(txtDateFrom.Value, "DD-MMM-YYYY") + "' and '" + Format(txtDateTo.Value, "DD-MMM-YYYY") + "' And Right(A.Type,1) <> 'L'" & _
                    " order by a.docdate,a.type,a.srl,A.sno"
                .mRepCode = "PICKDATA - WORKORDER"
                .lblheading.Caption = "Pick from Work Order"
                .Tag = "WorkOrderAddon"
                .mMultiSelect = False
                .Show vbModal
                txtWonumber.text = .Tag
                If .Tag <> "" Then
                    MRit.Open "Select Addon@D.Srl as ALink,W.*,Addon@D.*,WStk.Unit as RMUnit,WStk.Unit2 as RMUnit2 from WorkOrder W " _
                    & " Inner Join Workorderstk Wstk On " _
                    & " W.YearCode = WSTK.YearCode And W.Type = WSTK.Type And W.Prefix = WSTK.Prefix " _
                    & " And W.Sno = WSTK.Sno And W.Srl = WSTK.Srl " _
                    & " Inner Join Addon@D On W.Branch = Addon@D.Branch and " _
                    & " W.YearCode = Addon@D.YearCode And W.Type = Addon@D.Type And W.Prefix =Addon@D.Prefix " _
                    & " And W.Sno = Addon@D.Sno And W.Srl = Addon@D.Srl Where W.Branch = 'HO' And W.YearCode+W.Type+W.Prefix+W.Sno+W.srl = '" + .Tag + "'", CnnDatabase, adOpenKeyset, adLockOptimistic, adCmdText
                    If MRit.EOF <> True Then
                        txtdescr.text = MRit!Code + " Grade : " + MRit!xGrade + " THK : " + MRit!xThk + " Spec : " + MRit!xSpec
                        txtdescr.text = txtdescr.text + " OD : " + MRit!xOd + " NOI : " + MRit!xNoi + " Qty : " + CStr(MRit!Qty) + " Qty2 : " + CStr(MRit!Qty2) + " " + MRit!Unit2
                        F097.text = IIf(IsNull(MRit!F097) = True, "", MRit!F097)
                        f098.text = IIf(IsNull(MRit!f098) = True, "", MRit!f098)
                        f099.text = IIf(IsNull(MRit!f099) = True, "", MRit!f099)
                        f100.text = IIf(IsNull(MRit!f100) = True, "", MRit!f100)
                        f101.text = IIf(IsNull(MRit!f101) = True, "", MRit!f101)
                        f102.text = IIf(IsNull(MRit!f102) = True, "", MRit!f102)
                        F103.text = IIf(IsNull(MRit!F103) = True, "", MRit!F103)
                        lblAddonSrl.Caption = MRit!Alink
                    End If
                    MRit.Close
                End If
     End With
     Unload frmpickdata
End Sub
Private Sub cmdexit_Click()
    Unload Me
    Unload frmmain
    Unload frmpickdata
End Sub

Private Sub cmdsave_Click()
    If lblAddonSrl.Caption = "." Then
    Else
        CnnDatabase.Execute "Update Addon@D Set F097 = '" + F097.text + "' ,F098 = '" + f098.text + "',F099 = '" + f099.text + "', " _
        & " F100 = '" + f100.text + "' ,F101 = '" + f101.text + "' ,F102 = '" + f102.text + "' ,F103 = '" + F103.text + "'  Where " _
        & " Branch = 'HO' And YearCode+Type+Prefix+Sno+Srl  = '" + txtWonumber.text + "'"
        MsgBox "Record Saved ", vbOKOnly + vbInformation
    End If
    txtWonumber.text = ""
    txtdescr.text = ""
    lblAddonSrl.Caption = ""
End Sub

Private Sub Form_Load()
    Me.Width = 7725
    Me.Height = 6270
    txtDateFrom.Value = Now
    txtDateTo.Value = Now
End Sub
