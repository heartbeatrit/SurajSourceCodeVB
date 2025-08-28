VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmYeild 
   Appearance      =   0  'Flat
   BackColor       =   &H80000004&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Yield Sheet Report"
   ClientHeight    =   7680
   ClientLeft      =   3075
   ClientTop       =   2445
   ClientWidth     =   11415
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
   ScaleHeight     =   7680
   ScaleWidth      =   11415
   Visible         =   0   'False
   Begin VB.TextBox TxtTotal4 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   9120
      Locked          =   -1  'True
      TabIndex        =   64
      Top             =   4560
      Visible         =   0   'False
      Width           =   1215
   End
   Begin SSLProd.printdoc printdoc 
      Height          =   3735
      Left            =   3000
      TabIndex        =   48
      Top             =   2400
      Visible         =   0   'False
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   6588
   End
   Begin VB.TextBox TxtIssueBLPer 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   10200
      Locked          =   -1  'True
      TabIndex        =   63
      Top             =   6000
      Width           =   975
   End
   Begin VB.TextBox TxtIssueScrapPer 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   8160
      Locked          =   -1  'True
      TabIndex        =   61
      Top             =   6000
      Width           =   1095
   End
   Begin VB.TextBox TxtIssueRejectPer 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   6120
      Locked          =   -1  'True
      TabIndex        =   59
      Top             =   6000
      Width           =   1095
   End
   Begin VB.TextBox TxtIssueRLPer 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   3960
      Locked          =   -1  'True
      TabIndex        =   57
      Top             =   6000
      Width           =   1095
   End
   Begin VB.TextBox TxtIssueFper 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   1560
      Locked          =   -1  'True
      TabIndex        =   55
      Top             =   6000
      Width           =   1095
   End
   Begin VB.TextBox txtFk2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   2880
      Locked          =   -1  'True
      TabIndex        =   52
      Top             =   2040
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox txtWonumber 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   375
      Left            =   2040
      TabIndex        =   51
      Top             =   240
      Width           =   4695
   End
   Begin VB.TextBox TxtOrderFP 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   6720
      TabIndex        =   46
      Top             =   1080
      Visible         =   0   'False
      Width           =   1095
   End
   Begin MSComCtl2.DTPicker DTPCompeleteDate 
      Height          =   375
      Left            =   2280
      TabIndex        =   45
      Top             =   1080
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Enabled         =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   105250817
      CurrentDate     =   41157
   End
   Begin VB.TextBox txtBlPer 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   10200
      Locked          =   -1  'True
      TabIndex        =   44
      Top             =   5520
      Width           =   975
   End
   Begin VB.TextBox TxtScrapper 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   8160
      Locked          =   -1  'True
      TabIndex        =   42
      Top             =   5520
      Width           =   1110
   End
   Begin VB.TextBox TxtrejectionPer 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   6120
      Locked          =   -1  'True
      TabIndex        =   40
      Top             =   5520
      Width           =   1095
   End
   Begin VB.TextBox TxtRLPer 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   3960
      Locked          =   -1  'True
      TabIndex        =   38
      Top             =   5520
      Width           =   1095
   End
   Begin VB.TextBox TxtFinishYield 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   1560
      Locked          =   -1  'True
      TabIndex        =   36
      Top             =   5520
      Width           =   1095
   End
   Begin VB.TextBox TxtTotal3 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   6480
      Locked          =   -1  'True
      TabIndex        =   34
      Top             =   4560
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtP3 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   9120
      Locked          =   -1  'True
      TabIndex        =   33
      Top             =   2520
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox txtP2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   7800
      Locked          =   -1  'True
      TabIndex        =   32
      Top             =   2520
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox txtP1 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   6480
      Locked          =   -1  'True
      TabIndex        =   31
      Top             =   2520
      Width           =   1215
   End
   Begin VB.TextBox TxtRmk3 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   9120
      Locked          =   -1  'True
      TabIndex        =   30
      Top             =   2040
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtRmk2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   7800
      Locked          =   -1  'True
      TabIndex        =   29
      Top             =   2040
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtRm 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   6480
      Locked          =   -1  'True
      TabIndex        =   28
      Top             =   2040
      Width           =   1215
   End
   Begin VB.TextBox TxtTotal2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   4200
      Locked          =   -1  'True
      TabIndex        =   24
      Top             =   4560
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtTotal1 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   1560
      Locked          =   -1  'True
      TabIndex        =   23
      Top             =   4560
      Width           =   1215
   End
   Begin VB.TextBox TxtBl3 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   4200
      Locked          =   -1  'True
      TabIndex        =   22
      Top             =   3960
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox txtBl2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   2880
      Locked          =   -1  'True
      TabIndex        =   21
      Top             =   3960
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtBL1 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   1560
      Locked          =   -1  'True
      TabIndex        =   20
      Top             =   3960
      Width           =   1215
   End
   Begin VB.TextBox TxtScrap3 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   4200
      Locked          =   -1  'True
      TabIndex        =   19
      Top             =   3480
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtScrap2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   2880
      Locked          =   -1  'True
      TabIndex        =   18
      Top             =   3480
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtScrap1 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   1560
      Locked          =   -1  'True
      TabIndex        =   17
      Top             =   3480
      Width           =   1215
   End
   Begin VB.TextBox TxtReject3 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   4200
      Locked          =   -1  'True
      TabIndex        =   16
      Top             =   3000
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtReject2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   2880
      Locked          =   -1  'True
      TabIndex        =   15
      Top             =   3000
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtReject1 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   1560
      Locked          =   -1  'True
      TabIndex        =   14
      Top             =   3000
      Width           =   1215
   End
   Begin VB.TextBox TxtRl3 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   4200
      Locked          =   -1  'True
      TabIndex        =   13
      Top             =   2520
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtRl2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   2880
      Locked          =   -1  'True
      TabIndex        =   12
      Top             =   2520
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtRl1 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   1560
      Locked          =   -1  'True
      TabIndex        =   11
      Top             =   2520
      Width           =   1215
   End
   Begin VB.TextBox TxtFk3 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   4200
      Locked          =   -1  'True
      TabIndex        =   10
      Top             =   2040
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox txtFK1 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   1560
      Locked          =   -1  'True
      TabIndex        =   9
      Top             =   2040
      Width           =   1215
   End
   Begin XButtons.XButton cmdPrint 
      Height          =   465
      Left            =   8040
      TabIndex        =   47
      Top             =   7080
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Print"
      Picture         =   "FrmInvYield.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1049874
   End
   Begin XButtons.XButton cmdcancel 
      Height          =   465
      Left            =   10200
      TabIndex        =   49
      Top             =   7080
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmInvYield.frx":055A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1049874
   End
   Begin XButtons.XButton cmdAccept 
      Height          =   405
      Left            =   240
      TabIndex        =   50
      Tag             =   "PROD"
      Top             =   240
      Width           =   1590
      _ExtentX        =   2805
      _ExtentY        =   714
      ForeColor       =   0
      Caption         =   "&Pick Lot No"
      Picture         =   "FrmInvYield.frx":0AB4
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1049874
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   9120
      TabIndex        =   53
      Top             =   7080
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmInvYield.frx":0E86
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1049874
   End
   Begin XButtons.XButton CmdYPrint 
      Height          =   405
      Left            =   9480
      TabIndex        =   65
      Tag             =   "PROD"
      Top             =   240
      Width           =   1590
      _ExtentX        =   2805
      _ExtentY        =   714
      ForeColor       =   0
      Caption         =   "&Second Print"
      Picture         =   "FrmInvYield.frx":13E0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1049874
   End
   Begin VB.Label Label22 
      BackStyle       =   0  'Transparent
      Caption         =   "B.L.%"
      Height          =   255
      Left            =   9360
      TabIndex        =   62
      Top             =   6000
      Width           =   735
   End
   Begin VB.Label Label21 
      BackStyle       =   0  'Transparent
      Caption         =   "Scrap %"
      Height          =   255
      Left            =   7320
      TabIndex        =   60
      Top             =   6000
      Width           =   735
   End
   Begin VB.Label Label20 
      BackStyle       =   0  'Transparent
      Caption         =   "Reject %"
      Height          =   255
      Left            =   5160
      TabIndex        =   58
      Top             =   6000
      Width           =   855
   End
   Begin VB.Label Label19 
      BackStyle       =   0  'Transparent
      Caption         =   "RL/Excess %"
      Height          =   255
      Left            =   2760
      TabIndex        =   56
      Top             =   6000
      Width           =   1095
   End
   Begin VB.Label Label18 
      BackStyle       =   0  'Transparent
      Caption         =   "Issue Yield %"
      Height          =   255
      Left            =   240
      TabIndex        =   54
      Top             =   6000
      Width           =   1215
   End
   Begin VB.Label Label17 
      BackStyle       =   0  'Transparent
      Caption         =   "B.L. %"
      Height          =   375
      Left            =   9360
      TabIndex        =   43
      Top             =   5520
      Width           =   615
   End
   Begin VB.Label Label16 
      BackStyle       =   0  'Transparent
      Caption         =   "Scrap %"
      Height          =   375
      Left            =   7320
      TabIndex        =   41
      Top             =   5520
      Width           =   975
   End
   Begin VB.Label Label15 
      BackStyle       =   0  'Transparent
      Caption         =   "Reject %"
      Height          =   375
      Left            =   5160
      TabIndex        =   39
      Top             =   5520
      Width           =   975
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "RL/Excess %"
      Height          =   375
      Left            =   2760
      TabIndex        =   37
      Top             =   5520
      Width           =   1335
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Finish Yield %"
      Height          =   255
      Left            =   240
      TabIndex        =   35
      Top             =   5520
      Width           =   1215
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Total"
      Height          =   375
      Left            =   5760
      TabIndex        =   27
      Top             =   4560
      Width           =   615
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Pilger"
      Height          =   375
      Left            =   5760
      TabIndex        =   26
      Top             =   2520
      Width           =   615
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "RM Kg"
      Height          =   375
      Left            =   5760
      TabIndex        =   25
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
      Left            =   9360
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
      Left            =   4800
      TabIndex        =   1
      Top             =   1080
      Visible         =   0   'False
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
   Begin VB.Shape Shape1 
      BackStyle       =   1  'Opaque
      Height          =   735
      Left            =   -120
      Top             =   6960
      Width           =   12015
   End
End
Attribute VB_Name = "FrmYeild"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdaccept_Click()
    txtWonumber.text = ""
    With frmpickdata
            Dim MRit As New ADODB.Recordset, mWoNo As String
            MRit.Open "Select Distinct WoNumber From Stock S Where Store in ('100085','100069','100027','100047','100136') And WoNumber<>'' And Yearcode >= '00101042011'", CnnDatabase, adOpenDynamic, adLockReadOnly
            If MRit.EOF <> True Then
                Do While MRit.EOF <> True
                    mWoNo = mWoNo + "'" + MRit.Fields(0) + "',"
                    MRit.MoveNext
                Loop
            End If
            MRit.Close
            If mWoNo <> "" Then
                 mWoNo = Mid(mWoNo, 1, Len(mWoNo) - 1)
            End If
            If mWoNo <> "" Then
               .mRepStr = " from workorder as a" & _
                    " inner join itemmaster on itemmaster.code=a.code" & _
                    " Where A.yearcode+A.Type+A.Prefix+A.Srl in (" + mWoNo + ") And  a.Pending<>0 And Right(A.Type,1) = 'L'" & _
                    " order by a.docdate,a.type,a.srl"
            Else
                MsgBox "Data not found", vbCritical
                Exit Sub
            End If
                .mRepCode = "PICKDATA - WORKORDER"
                .lblheading.Caption = "Pick from Work Order"
                .Tag = "WorkOrder"
                .mMultiSelect = True
                .Show vbModal
                txtWonumber.text = .Tag
                If .Tag <> "" Then
                    Dim mTotalLot As String
                    'mTotalLot = FindValue("Select Isnull(F006,'') From AddonWo Where YearCode+Type+Prefix+Srl = '" + txtWonumber.text + "'")
                    TxtRm.text = FindValue("Select Isnull(Sum(Qty),0) From WorkOrderstk Where YearCode+Type+Prefix+Srl In  (" + txtWonumber.text + ")")
                    If FindValue("Select Top 1 isnull(Docdate,'') From Stock Where WoNumber in (" + txtWonumber.text + ") And Store in ('100085','100069','100027','100047','100136') And Qty >0") <> "" Then
                        DTPCompeleteDate.Value = FindValue("Select Top 1 isnull(Docdate,'') From Stock Where WoNumber in (" + txtWonumber.text + ") And Store in ('100085','100069','100027','100047','100136') And Qty >0")
                    End If
                    Dim mFinishQty As Double
                    If FindValue("Select Isnull(Qty,0) From Ordersstk Where YearCode+Type+Prefix+Sno+Srl in (Select WoParent from WorkOrder W Where Right(Type,1)<>'L' And YearCode+Type+Sno+Srl in (Select Distinct WoParent from WorkOrder Where YearCode+Type+Prefix+Srl in (" + txtWonumber.text + ")))") <> "" Then
                        mFinishQty = FindValue("Select Isnull(Qty,0) From Ordersstk Where YearCode+Type+Prefix+Sno+Srl in (Select WoParent from WorkOrder W Where Right(Type,1)<>'L' And YearCode+Type+Sno+Srl in (Select Distinct WoParent from WorkOrder Where YearCode+Type+Prefix+Srl  in (" + txtWonumber.text + ")))")
                    End If
                    txtFK1.text = FindValue("Select Sum(qty) From Stock Where WoNumber in (" + txtWonumber.text + ") And Store in ('100085','100069','100027','100047','100136') And Qty >0")
                    
                    TxtRl1.text = FindValue("Select Sum(qty) From Stock Where WoNumber in  (" + txtWonumber.text + ") And Wasteflag='R' And Qty >0 And Subtype ='MP'")
                    TxtScrap1.text = FindValue("Select Isnull(Sum(Qty),0) From Stock S Where Wonumber in (" + txtWonumber.text + ") And WasteFlag = 'W' And (Code Like 'SCRAP%' or Code not Like 'WASTE%')")
                    TxtReject1.text = FindValue("Select Isnull(Sum(Qty),0) From Stock S Where Wonumber IN (" + txtWonumber.text + ") And WasteFlag = 'W' And Code not Like 'SCRAP%' And Code not Like 'WASTE%'")
                    TxtBL1.text = FindValue("Select Isnull(Sum(Abs(Qty)),0) From Stock S Where Wonumber in (" + txtWonumber.text + ") And WasteFlag = 'L'")
                    
                    'Percentage
                    If Val(txtFK1.text) <> 0 Then TxtFinishYield.text = Round(Val(txtFK1.text) / Val(TxtRm.text) * 100, 3)
                    'TxtFinishYield.text = TxtRm.text / txtFK1.text * 100
                    If Val(TxtRl1.text) <> 0 Then TxtRLPer.text = Round(Val(TxtRl1.text) / Val(TxtRm.text) * 100, 3)
                    If Val(TxtReject1.text) <> 0 And Val(TxtRm.text) <> 0 Then TxtrejectionPer.text = Round(Val(TxtReject1.text) / Val(TxtRm.text) * 100, 3)
                    If Val(TxtScrap1.text) <> 0 Then TxtScrapper.text = Round(Val(TxtScrap1.text) / Val(TxtRm.text) * 100, 3)
                    If Val(TxtBL1.text) <> 0 Then txtBlPer.text = Round(Val(TxtBL1.text) / Val(TxtRm.text) * 100, 3)
                    If Val(txtFK1.text) <> 0 Then TxtTotal1.text = Round(Val(txtFK1.text) + Val(TxtRl1.text) + Val(TxtScrap1.text) + Val(TxtReject1.text) + Val(TxtBL1.text), 3)
                    
                    'Issue
                    Dim mFKg As Double
                    mFKg = FindValue("Select Sum(Qty) From WorkOrder Where YearCode+Type+Prefix+Srl In (" + txtWonumber.text + ")")
                    
                    If Val(mFKg) <> 0 Then TxtIssueFper.text = Round(Val(Val(mFKg) / Val(TxtRm.text)) * 100, 3)
                    
                    'If Val(TxtRl1.text) <> 0 Then TxtIssueRLPer.text = Round(Val(TxtRl1.text) / Val(TxtRm.text), 3)
                    'If Val(TxtReject1.text) <> 0 Then TxtIssueRejectPer.text = Round(Val(TxtReject1.text) / Val(TxtRm.text), 3)
                    'If Val(TxtScrap1.text) <> 0 Then TxtIssueScrapPer.text = Round(Val(TxtScrap1.text) / Val(TxtRm.text), 4)
                    'If Val(TxtBL1.text) <> 0 Then TxtIssueBLPer.text = Round(Val(TxtBL1.text) / Val(TxtRm.text), 4)
                End If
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

Private Sub cmdPrint_Click()
    printdoc.getdesigndata "WO"
    printdoc.Top = (Me.Height - printdoc.Height) / 2
    printdoc.Left = (Me.Width - printdoc.Width) / 2
    'Printdoc.txtcopy.Visible = True
    'Text1.Visible = True
    printdoc.Visible = True
End Sub

Private Sub cmdsave_Click()
    CnnDatabase.Execute "Update WorkOrder Set pending = 0 Where YearCode+Type+Prefix+Srl in (" + txtWonumber.text + ")"
    cmdPrint_Click
End Sub

Private Sub CmdYPrint_Click()
    txtWonumber.text = ""
    With frmpickdata
            Dim MRit As New ADODB.Recordset, mWoNo As String
            MRit.Open "Select Distinct WoNumber From Stock S Where Store in ('100085','100069','100027','100047','100136') And WoNumber<>'' And Yearcode > '00101042012'", CnnDatabase, adOpenDynamic, adLockReadOnly
            If MRit.EOF <> True Then
                Do While MRit.EOF <> True
                    mWoNo = mWoNo + "'" + MRit.Fields(0) + "',"
                    MRit.MoveNext
                Loop
            End If
            MRit.Close
            If mWoNo <> "" Then
                 mWoNo = Mid(mWoNo, 1, Len(mWoNo) - 1)
            End If
            If mWoNo <> "" Then
               .mRepStr = " from workorder as a" & _
                    " inner join itemmaster on itemmaster.code=a.code" & _
                    " Where A.yearcode+A.Type+A.Prefix+A.Srl in (" + mWoNo + ") And  a.Pending=0 And Right(A.Type,1) = 'L'" & _
                    " order by a.docdate,a.type,a.srl"
            Else
                MsgBox "Data not found", vbCritical
                Exit Sub
            End If
                .mRepCode = "PICKDATA - WORKORDER"
                .lblheading.Caption = "Pick from Work Order"
                .Tag = "WorkOrder"
                .mMultiSelect = True
                .Show vbModal
                txtWonumber.text = .Tag
                If .Tag <> "" Then
                    Dim mTotalLot As String
                    TxtRm.text = FindValue("Select Qty From WorkOrderstk Where YearCode+Type+Prefix+Srl = '" + txtWonumber.text + "'")
                    If FindValue("Select Top 1 isnull(Docdate,'') From Stock Where WoNumber = '" + txtWonumber.text + "' And Store in ('100085','100069','100027','100047','100136') And Qty >0") <> "" Then
                        DTPCompeleteDate.Value = FindValue("Select Top 1 isnull(Docdate,'') From Stock Where WoNumber = '" + txtWonumber.text + "' And Store in ('100085','100069','100027','100047','100136') And Qty >0")
                    End If
                    Dim mFinishQty As Double
                    If FindValue("Select Isnull(Qty,0) From Ordersstk Where YearCode+Type+Prefix+Sno+Srl in (Select WoParent from WorkOrder W Where Right(Type,1)<>'L' And YearCode+Type+Sno+Srl in (Select Distinct WoParent from WorkOrder Where YearCode+Type+Prefix+Srl ='" + txtWonumber.text + "'))") <> "" Then
                        mFinishQty = FindValue("Select Isnull(Qty,0) From Ordersstk Where YearCode+Type+Prefix+Sno+Srl in (Select WoParent from WorkOrder W Where Right(Type,1)<>'L' And YearCode+Type+Sno+Srl in (Select Distinct WoParent from WorkOrder Where YearCode+Type+Prefix+Srl ='" + txtWonumber.text + "'))")
                    End If
                    
                    txtFK1.text = FindValue("Select Sum(qty) From Stock Where WoNumber = '" + txtWonumber.text + "' And Store in ('100085','100069','100027','100047','100136') And Qty >0")
                    TxtRl1.text = FindValue("Select Sum(qty) From Stock Where WoNumber in  (" + txtWonumber.text + ") And Wasteflag='R' And Qty >0 And Subtype ='MP'")
                    TxtScrap1.text = FindValue("Select Isnull(Sum(Qty),0) From Stock S Where Wonumber = '" + txtWonumber.text + "' And WasteFlag = 'W' And Code Like 'SCRAP%' And Code not Like 'WASTE%'")
                    TxtReject1.text = FindValue("Select Isnull(Sum(Qty),0) From Stock S Where Wonumber = '" + txtWonumber.text + "' And WasteFlag = 'W' And (Code not Like 'SCRAP%' or Code not Like 'WASTE%')")
                    TxtBL1.text = FindValue("Select Isnull(Sum(Qty),0) From Stock S Where Wonumber = '" + txtWonumber.text + "' And WasteFlag = 'L'")
                    
                    'Percentage
                    If Val(txtFK1.text) <> 0 Then TxtFinishYield.text = Round(Val(txtFK1.text) / Val(TxtRm.text) * 100, 3)
                    'TxtFinishYield.text = TxtRm.text / txtFK1.text * 100
                    If Val(TxtRl1.text) <> 0 Then TxtRLPer.text = Round(Val(TxtRl1.text) / Val(TxtRm.text) * 100, 3)
                    If Val(TxtReject1.text) <> 0 And Val(TxtRm.text) <> 0 Then TxtrejectionPer.text = Round(Val(TxtReject1.text) / Val(TxtRm.text) * 100, 3)
                    If Val(TxtScrap1.text) <> 0 Then TxtScrapper.text = Round(Val(TxtScrap1.text) / Val(TxtRm.text) * 100, 3)
                    If Val(TxtBL1.text) <> 0 Then txtBlPer.text = Round(Val(TxtBL1.text) / Val(TxtRm.text) * 100, 3)
                    If Val(txtFK1.text) <> 0 Then TxtTotal1.text = Round(Val(txtFK1.text) + Val(TxtRl1.text) + Val(TxtScrap1.text) + Val(TxtReject1.text) + Val(TxtBL1.text), 3)
                    
                    'Issue
                    
                    Dim mFKg As Double
                    mFKg = FindValue("Select Sum(Qty) From WorkOrder Where YearCode+Type+Prefix+Srl In (" + txtWonumber.text + ")")
                    
                    If Val(mFKg) <> 0 Then TxtIssueFper.text = Round(Val(Val(mFKg) / Val(TxtRm.text)) * 100, 3)
                    
                End If
    End With
  Unload frmpickdata
  CmdPrint.Enabled = True
  cmdSave.Enabled = False
End Sub

Private Sub Form_Load()
    formcenter FrmYeild
    CmdPrint.Enabled = False
End Sub

Private Sub Form_Unload(Cancel As Integer)
    End
End Sub

Private Sub PrintDoc_cancelprint()
    printdoc.Visible = False
   ' txtcopy.Visible = False
End Sub
Private Sub printdoc_printdoc()
    pointerglass
    Call PrintVoucher(txtWonumber.text, printdoc.mdesignname)
    printdoc.Visible = False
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
    mpage = 1
    For i = 0 To mpage - 1
    Dim rsDocDesign As New ADODB.Recordset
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
            msqlstr = " from WorkOrder " _
                & " Inner Join AddonWO on WorkOrder.YearCode= AddonWO.YearCode And WorkOrder.Type=AddonWo.Type And WorkOrder.Prefix=AddonWo.Prefix and WorkOrder.Srl = AddonWo.Srl " _
                & " Left Outer Join Stock on Stock.WoNumber = WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl " _
                & " Left Outer Join WorkOrder W on WorkOrder.WoParent = W.YearCode+W.Type+W.Sno+W.Srl And Right(W.Type,1)<>'L'" _
                & " Left Outer Join Ordersstk On W.WoParent = Ordersstk.YearCode+Ordersstk.Type+Ordersstk.Prefix+ORdersstk.Sno+Ordersstk.Srl " _
                & " Where WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl in  (" + txtWonumber.text + ") Group By WorkOrder.YearCode,WorkOrder.Type,WorkOrder.Prefix,WorkOrder.Srl,Ordersstk.Qty,Ordersstk.Qty2"
                
            Call PrintDocHeader(rsDocDesign, msqlstr, 100, 100)
        End If
        rsDocDesign.Close
        
        'Col.Header Part
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
        If rsDocDesign.EOF = False Then
            msqlstr = " from WorkOrder " _
                & " Inner Join AddonWO on WorkOrder.YearCode= AddonWO.YearCode And WorkOrder.Type=AddonWo.Type And WorkOrder.Prefix=AddonWo.Prefix and WorkOrder.Srl = AddonWo.Srl " _
                & " Left Outer Join Stock on Stock.WoNumber = WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl " _
                & " Left Outer Join WorkOrder W on WorkOrder.WoParent = W.YearCode+W.Type+W.Sno+W.Srl And Right(W.Type,1)<>'L'" _
                & " Left Outer Join Ordersstk On W.WoParent = Ordersstk.YearCode+Ordersstk.Type+Ordersstk.Prefix+ORdersstk.Sno+Ordersstk.Srl " _
                & " Where WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl in (" + txtWonumber.text + ") Group By WorkOrder.YearCode,WorkOrder.Type,WorkOrder.Prefix,WorkOrder.Srl,WorkOrder.WoParent,AddonWO.F201,Ordersstk.Qty,Ordersstk.Qty2"
                
            Call PrintDocHeader(rsDocDesign, msqlstr, 100, 100)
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
            msqlstr = " from WorkOrder " _
                & " Inner Join AddonWO on WorkOrder.YearCode= AddonWO.YearCode And WorkOrder.Type=AddonWo.Type And WorkOrder.Prefix=AddonWo.Prefix and WorkOrder.Srl = AddonWo.Srl " _
                & " Left Outer Join Stock on Stock.WoNumber = WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl And Stock.Subtype='MP'" _
                & " Where WorkOrder.YearCode+WorkOrder.Type+WorkOrder.Prefix+WorkOrder.Srl in (" + txtWonumber.text + ")  Group By WorkOrder.YearCode,WorkOrder.Type,WorkOrder.Prefix,WorkOrder.Srl"
            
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


