VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmOrders 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0FFC0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Order Delivery Date"
   ClientHeight    =   8685
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   11835
   BeginProperty Font 
      Name            =   "Cambria"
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
   ScaleHeight     =   8685
   ScaleWidth      =   11835
   Begin VB.TextBox txtNoofdays1 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   120
      TabIndex        =   31
      Top             =   5280
      Width           =   615
   End
   Begin VB.TextBox TxtNoofdays2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   120
      TabIndex        =   36
      Top             =   5760
      Width           =   615
   End
   Begin VB.TextBox TxtNoofdays3 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   120
      TabIndex        =   41
      Top             =   6240
      Width           =   615
   End
   Begin VB.TextBox TxtNoofdays4 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   120
      TabIndex        =   47
      Top             =   6720
      Width           =   615
   End
   Begin VB.TextBox TxtNoofdays5 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   120
      TabIndex        =   56
      Top             =   7200
      Width           =   615
   End
   Begin VB.TextBox TxtCno1 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   5640
      TabIndex        =   35
      Top             =   5280
      Width           =   2295
   End
   Begin VB.TextBox TxtCno2 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   5640
      TabIndex        =   40
      Top             =   5760
      Width           =   2295
   End
   Begin VB.TextBox TxtCno3 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   5640
      TabIndex        =   45
      Top             =   6240
      Width           =   2295
   End
   Begin VB.TextBox TxtCno4 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   5640
      TabIndex        =   55
      Top             =   6720
      Width           =   2295
   End
   Begin VB.TextBox TxtCno5 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   5640
      TabIndex        =   59
      Top             =   7200
      Width           =   2295
   End
   Begin MSComCtl2.DTPicker FromDate 
      Height          =   375
      Left            =   1560
      TabIndex        =   2
      Top             =   240
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   128319489
      CurrentDate     =   41772
   End
   Begin VB.TextBox txtWonumber 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   375
      Left            =   1560
      TabIndex        =   0
      Top             =   840
      Width           =   5175
   End
   Begin XButtons.XButton cmdAccept 
      Height          =   405
      Left            =   120
      TabIndex        =   1
      Tag             =   "PROD"
      Top             =   840
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   714
      ForeColor       =   0
      Caption         =   "&Pick OA"
      Picture         =   "FrmOrders.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1311988
   End
   Begin MSComCtl2.DTPicker ToDate 
      Height          =   375
      Left            =   3840
      TabIndex        =   3
      Top             =   240
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   128319489
      CurrentDate     =   41772
   End
   Begin SSLProd.allocation allocation 
      Height          =   1455
      Left            =   3360
      TabIndex        =   27
      Top             =   1560
      Width           =   4095
      _ExtentX        =   7223
      _ExtentY        =   2566
   End
   Begin XButtons.XButton cmdcancel 
      Height          =   465
      Left            =   10680
      TabIndex        =   28
      Top             =   8160
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmOrders.frx":03D2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1311988
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   9600
      TabIndex        =   29
      Top             =   8160
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmOrders.frx":092C
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1311988
   End
   Begin XButtons.XButton XButton3 
      Height          =   405
      Left            =   120
      TabIndex        =   30
      Tag             =   "PROD"
      Top             =   8220
      Visible         =   0   'False
      Width           =   2070
      _ExtentX        =   3651
      _ExtentY        =   714
      ForeColor       =   0
      Caption         =   "&Delivery Schedule"
      Picture         =   "FrmOrders.frx":0E86
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1311988
   End
   Begin SSLProd.numtxt TxtMtrqty1 
      Height          =   375
      Left            =   4080
      TabIndex        =   34
      Top             =   5280
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
   End
   Begin SSLProd.numtxt TxtDelQty1 
      Height          =   375
      Left            =   2520
      TabIndex        =   33
      Top             =   5280
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
   End
   Begin MSComCtl2.DTPicker DtpdelDate1 
      Height          =   375
      Left            =   960
      TabIndex        =   32
      Top             =   5280
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   128319489
      CurrentDate     =   41453
   End
   Begin MSComCtl2.DTPicker DTPdelDate2 
      Height          =   375
      Left            =   960
      TabIndex        =   37
      Top             =   5760
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   128319489
      CurrentDate     =   41453
   End
   Begin MSComCtl2.DTPicker DTPdelDate3 
      Height          =   375
      Left            =   960
      TabIndex        =   42
      Top             =   6240
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   128319489
      CurrentDate     =   41453
   End
   Begin MSComCtl2.DTPicker DTPdelDate4 
      Height          =   375
      Left            =   960
      TabIndex        =   49
      Top             =   6720
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   128319489
      CurrentDate     =   41453
   End
   Begin MSComCtl2.DTPicker DTPdelDate5 
      Height          =   375
      Left            =   960
      TabIndex        =   57
      Top             =   7200
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   128319489
      CurrentDate     =   41453
   End
   Begin SSLProd.numtxt TxtDelQty2 
      Height          =   375
      Left            =   2520
      TabIndex        =   38
      Top             =   5760
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
   End
   Begin SSLProd.numtxt TxtDelQty3 
      Height          =   375
      Left            =   2520
      TabIndex        =   43
      Top             =   6240
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
   End
   Begin SSLProd.numtxt TxtDelQty4 
      Height          =   375
      Left            =   2520
      TabIndex        =   51
      Top             =   6720
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
   End
   Begin SSLProd.numtxt TxtDelQty5 
      Height          =   375
      Left            =   2520
      TabIndex        =   58
      Top             =   7200
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
   End
   Begin SSLProd.numtxt TxtMtrqty2 
      Height          =   375
      Left            =   4080
      TabIndex        =   39
      Top             =   5760
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
   End
   Begin SSLProd.numtxt TxtMtrqty3 
      Height          =   375
      Left            =   4080
      TabIndex        =   44
      Top             =   6240
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
   End
   Begin SSLProd.numtxt TxtMtrqty4 
      Height          =   375
      Left            =   4080
      TabIndex        =   53
      Top             =   6720
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
   End
   Begin SSLProd.numtxt TxtMtrqty5 
      Height          =   375
      Left            =   4080
      TabIndex        =   6
      Top             =   7200
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
   End
   Begin VB.Label Label16 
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
      TabIndex        =   54
      Top             =   4920
      Width           =   615
   End
   Begin VB.Label Label15 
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
      TabIndex        =   52
      Top             =   4920
      Width           =   1575
   End
   Begin VB.Label Label14 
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
      TabIndex        =   50
      Top             =   4920
      Width           =   1215
   End
   Begin VB.Label Label13 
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
      TabIndex        =   48
      Top             =   4920
      Width           =   1215
   End
   Begin VB.Label Label12 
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
      TabIndex        =   46
      Top             =   4920
      Width           =   1215
   End
   Begin VB.Label lblQty2 
      BackStyle       =   0  'Transparent
      Caption         =   "...................."
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   5520
      TabIndex        =   26
      Top             =   3600
      Width           =   1335
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "2nd Qty  in"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3480
      TabIndex        =   25
      Top             =   3600
      Width           =   1095
   End
   Begin VB.Label LblsecondUnit 
      BackStyle       =   0  'Transparent
      Caption         =   "...................."
      ForeColor       =   &H00FF0000&
      Height          =   375
      Left            =   4800
      TabIndex        =   24
      Top             =   3600
      Width           =   375
   End
   Begin VB.Label LblFirstUnit 
      BackStyle       =   0  'Transparent
      Caption         =   "...................."
      ForeColor       =   &H00FF0000&
      Height          =   375
      Left            =   840
      TabIndex        =   23
      Top             =   3600
      Width           =   255
   End
   Begin VB.Label lblDQty 
      BackStyle       =   0  'Transparent
      Caption         =   "...................."
      ForeColor       =   &H00FF0000&
      Height          =   375
      Left            =   7680
      TabIndex        =   22
      Top             =   3600
      Width           =   1335
   End
   Begin VB.Label lblqty 
      BackStyle       =   0  'Transparent
      Caption         =   "...................."
      ForeColor       =   &H00FF0000&
      Height          =   375
      Left            =   1560
      TabIndex        =   21
      Top             =   3600
      Width           =   1335
   End
   Begin VB.Label LblParty 
      BackStyle       =   0  'Transparent
      Caption         =   "...................."
      ForeColor       =   &H00FF0000&
      Height          =   495
      Left            =   1560
      TabIndex        =   20
      Top             =   3120
      Width           =   6375
   End
   Begin VB.Label LblProduct 
      BackStyle       =   0  'Transparent
      Caption         =   "...................."
      ForeColor       =   &H00FF0000&
      Height          =   375
      Left            =   9000
      TabIndex        =   19
      Top             =   1560
      Width           =   3975
   End
   Begin VB.Label lbldate 
      BackStyle       =   0  'Transparent
      Caption         =   "...................."
      ForeColor       =   &H00FF0000&
      Height          =   375
      Left            =   9000
      TabIndex        =   18
      Top             =   840
      Width           =   1455
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Order Date"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   7560
      TabIndex        =   17
      Top             =   840
      Width           =   1215
   End
   Begin VB.Label LblPending 
      BackStyle       =   0  'Transparent
      Caption         =   "...................."
      ForeColor       =   &H00FF0000&
      Height          =   375
      Left            =   10200
      TabIndex        =   16
      Top             =   3600
      Width           =   1335
   End
   Begin VB.Label LblItemCode 
      BackStyle       =   0  'Transparent
      Caption         =   "...................."
      ForeColor       =   &H00FF0000&
      Height          =   375
      Left            =   1560
      TabIndex        =   15
      Top             =   2040
      Width           =   1455
   End
   Begin VB.Label lblSno 
      BackStyle       =   0  'Transparent
      Caption         =   "...................."
      ForeColor       =   &H00FF0000&
      Height          =   375
      Left            =   1560
      TabIndex        =   14
      Top             =   1560
      Width           =   855
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Pending"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   9240
      TabIndex        =   13
      Top             =   3600
      Width           =   855
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Dispatch Qty "
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6360
      TabIndex        =   12
      Top             =   3600
      Width           =   1215
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Qty  in"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   11
      Top             =   3600
      Width           =   1215
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Party  Name"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   10
      Top             =   3120
      Width           =   1335
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Product Name"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7560
      TabIndex        =   9
      Top             =   1560
      Width           =   1335
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Product Code "
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   8
      Top             =   2040
      Width           =   1215
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Sno "
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   7
      Top             =   1560
      Width           =   1215
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "To"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3240
      TabIndex        =   5
      Top             =   240
      Width           =   255
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "From Date"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   240
      Width           =   1575
   End
   Begin VB.Shape Shape1 
      BackStyle       =   1  'Opaque
      Height          =   720
      Left            =   -120
      Top             =   8040
      Width           =   14775
   End
End
Attribute VB_Name = "FrmOrders"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public mTempDelyAddon As String, mTempAlloc As String, medit As String
Private Sub cmdaccept_Click()
        FrmdelySchedule.medit = ""
        txtWonumber.text = ""
        allocation.Visible = True
        Dim mFromdate As String, mToDate As String, rsFind As New ADODB.Recordset
        mFromdate = Format(FromDate.Value, "dd-mmm-yyyy")
        mToDate = Format(ToDate.Value, "dd-mmm-yyyy")
        With frmpickdata
                .mRepCode = "PICKDATA - ORDER1"
                .mRepStr = " from OrdersStk as a" & _
                " inner join itemmaster on itemmaster.code=a.code" & _
                " where a.subtype='OS' and a.Pending>0 And  A.cancflag = 0 and a.closeflag=0 And a.dOCDATE Between '" & Format(mFromdate, "dd-mmm-yyyy") & "' And '" & Format(mToDate, "dd-mmm-yyyy") & "'" & _
                " order by a.docdate,a.type,a.srl"
                .lblheading.Caption = "Pick from Orders"
                .mMultiSelect = False
                .Tag = "Indent"
                .Show vbModal
                If .Tag <> "" Then
                    txtWonumber.text = .Tag
                    OpenRsView rsFind, "Ordersstk", "Branch = 'HO' And YearCode+Type+Prefix+Sno+Srl in ('" + txtWonumber.text + "') And cancflag = 0 ", , "*"
                    If rsFind.EOF <> True Then
                        Do While rsFind.EOF <> True
                            LblItemCode.Caption = rsFind.Fields("Code")
                            lblqty.Caption = rsFind.Fields("Qty")
                            LblProduct.Caption = FindValue("Select name from Itemmaster where code = '" + rsFind!Code + "'")
                            LblParty.Caption = FindValue("Select name from Master where code = '" + rsFind!Party + "'")
                            lblSno.Caption = rsFind.Fields("Sno")
                            'gBranch = rsFind.Fields("Branch")
                            gYearcode = rsFind.Fields("YearCode")
                            gType = rsFind.Fields("Type")
                            gPrefix = rsFind.Fields("Prefix")
                            gSrl = rsFind.Fields("Srl")
                            gPrefix = rsFind.Fields("Prefix")
                            Dim mOrdNumber As String
                            mOrdNumber = rsFind!YearCode + rsFind!Type + rsFind!Prefix + rsFind!Sno + rsFind!srl
                            lblDQty.Caption = FindValue("Select Isnull(Sum(Qty),0) From Stock S Where OrdNumber = '" + mOrdNumber + "' And branch = '" + gBranch + "'")
                            gSubtype = rsFind.Fields("Subtype")
                            LblPending.Caption = rsFind.Fields("Pending")
                            lblqty.Caption = Round(lblqty.Caption, 4)
                            LblPending.Caption = Round(LblPending.Caption, 4)
                            lbldate.Caption = Format(rsFind.Fields("Docdate"), "dd-mmm-yyyy")
                            LblFirstUnit.Caption = rsFind!unit
                            LblsecondUnit.Caption = rsFind!Unit2
                            lblQty2.Caption = Round(rsFind!Qty2, 4)
                            'LblPending.Caption =
                            Call allocation.GetData(LblItemCode.Caption)
                            allocation.PickDataFromTable rsFind
                            rsFind.MoveNext
                        Loop
                    End If
                    rsFind.Close
                End If
        End With
        Unload frmpickdata
        
        
        If txtWonumber.text <> "" Then
            If FindValue("Select COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'DlySchedule'  And COLUMN_NAME ='ContainerNo'") = "" Then
                    CnnDatabase.Execute "Alter Table DlySchedule Add ContainerNo Varchar(254)"
                    CnnDatabase.Execute "Update DlySchedule Set ContainerNo = '' "
            End If
            If gSubtype = "OS" Then
                EditData
            Else
                EditData
            End If
        End If
End Sub

Private Sub cmdcancel_Click()
    Unload Me
    Unload frmmain
End Sub

Private Sub cmdsave_Click()
    TempSaveData
    CnnDatabase.BeginTrans
        CnnDatabase.Execute "Delete From DlySchedule Where Branch = '" + gBranch + "' And Yearcode='" + gYearcode + "' And type ='" + gType + "' And Prefix ='" + gPrefix + "' And Srl = '" + gSrl + "' And Code='" + LblItemCode.Caption + "' And Sno = '" + FrmOrders.lblSno.Caption + "'"
    CnnDatabase.CommitTrans
    
    CnnDatabase.BeginTrans
        CnnDatabase.Execute "Insert into Dlyschedule Select * From " + mTempDelyAddon + ""
    CnnDatabase.CommitTrans
    
    MsgBox "Record Saved", vbOKOnly + vbInformation
    
    txtWonumber.text = ""
    lbldate.Caption = ""
    lblcode = ""
    LblProduct.Caption = ""
    LblParty.Caption = ""
    lblqty.Caption = ""
    lblDQty.Caption = ""
    LblPending.Caption = ""
    lblSno.Caption = ""
    gSubtype = ""
    gSrl = ""
    gYearcode = ""
    gType = ""
    FrmdelySchedule.medit = ""
    LblItemCode.Caption = ""
    LblFirstUnit.Caption = ""
    LblsecondUnit.Caption = ""
    DtpdelDate1.Value = Format(Now, "dd-mmm-yyyy")
    TxtDelQty1.text = 0
    txtNoofdays1.text = 0
    DTPdelDate2.Value = Format(Now, "dd-mmm-yyyy")
    TxtDelQty1.text = 0
    TxtDelQty2.text = 0
    TxtDelQty3.text = 0
    TxtDelQty4.text = 0
    TxtDelQty5.text = 0
    TxtMtrqty1.text = 0
    TxtMtrqty2.text = 0
    TxtMtrqty3.text = 0
    TxtMtrqty4.text = 0
    TxtMtrqty5.text = 0
    txtNoofdays1.text = 0
    TxtNoofdays2.text = 0
    TxtNoofdays3.text = 0
    TxtNoofdays4.text = 0
    TxtNoofdays5.text = 0
    lblQty2.Caption = 0
    allocation.Visible = False
    CnnDatabase.Execute "Delete From  " + mTempAlloc + ""
    CnnDatabase.Execute "Delete From " + mTempDelyAddon + ""
End Sub

Private Sub Form_Load()
  '  FrmOrders.Height = 6030
  '  FrmOrders.Width = 8235
    mTempDelyAddon = TempFileCreate("Dlyschedule", "")
    FrmDelyScheduleNew.mTempDelyAddon = mTempDelyAddon
    FromDate.Value = Now
    ToDate.Value = Now
    mTempAlloc = tempfileallocation
    
End Sub

Private Sub XButton3_Click()
    With FrmDelyScheduleNew
        .Show vbModal
    End With
    Unload FrmDelyScheduleNew
End Sub


'Public Sub TempSaveData()
'    If gSubtype = "OS" Then gMaintype = "SL"
'    If Val(TxtDelQty1.text) = 0 Then Exit Sub
'    If gSubtype = "OS" Then
'        CnnDatabase.Execute "Delete From " + mTempDelyAddon + " Where Code='" + FrmOrders.LblItemCode.Caption + "' And Sno = '" + FrmOrders.lblSno.Caption + "'"
'    Else
'        CnnDatabase.Execute "Delete From " + mTempDelyAddon + " Where Code='" + FrmIndent.cmbitemcode.text + "' And QtyEqsn = '" + FrmIndent.txtsno.text + "'"
'    End If
'    Dim rsAddon As New ADODB.Recordset, i As Integer
'    With rsAddon
'        .Open "Select * from " + mTempDelyAddon + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
'        For i = 1 To 5
'
'        If Val(TxtDelQty1.text) <> 0 And i = 1 Then
'            .AddNew
'            NullValueChange rsAddon
'            !QtyEqsn = "00001"
'            !YearCode = gYearcode
'            !Branch = gBranch
'            If gSubtype = "OS" Then
'                !mainType = "SL"
'            Else
'                If gSubtype = "MR" Then
'                    !mainType = "IV"
'                Else
'                    !mainType = "PR"
'                End If
'            End If
'            !SubType = gSubtype
'            !Type = gType
'            !Prefix = gPrefix
'            !srl = gSrl
'            If gSubtype = "OS" Then
'                !Code = FrmOrders.LblItemCode.Caption
'            Else
'                !Code = FrmIndent.cmbitemcode.text
'            End If
'            !DlyDate = Format(DtpdelDate1.Value, "dd-mmm-yyyy")
'            !Qty = Val(TxtDelQty1.text)
'            !TouchValue = GetTouchValue
'            !Authorise = "A00"
'            !Authids = gUser
'            !HWserial = gHWSerial
'            !HWserial2 = gHWSerial
'            !EnteredBy = gUser
'            !ContainerNo = TxtCno1.text
'            If gSubtype = "OS" Then
'                !Sno = FrmOrders.lblSno.Caption
'            Else
'                !Sno = FrmIndent.txtsno.text
'            End If
'            .Update
'        ElseIf Val(TxtDelQty2.text) <> 0 And i = 2 Then
'            .AddNew
'            NullValueChange rsAddon
'            !QtyEqsn = "00002"
'            !YearCode = gYearcode
'            !Branch = gBranch
'            !mainType = gMaintype
'            !SubType = gSubtype
'            !Type = gType
'            !Prefix = gPrefix
'            !srl = gSrl
'
'            If gSubtype = "OS" Then
'                !Code = FrmOrders.LblItemCode.Caption
'            Else
'                !Code = FrmIndent.cmbitemcode.text
'            End If
'            !DlyDate = Format(DTPdelDate2.Value, "dd-mmm-yyyy")
'            !Qty = Val(TxtDelQty2.text)
'            !TouchValue = GetTouchValue
'            !Authorise = "A00"
'            !Authids = gUser
'            !HWserial = gHWSerial
'            !HWserial2 = gHWSerial
'            !EnteredBy = gUser
'            !ContainerNo = TxtCno2.text
'            If gSubtype = "OS" Then
'                !Sno = FrmOrders.lblSno.Caption
'            Else
'                !Sno = FrmIndent.txtsno.text
'            End If
'            .Update
'        ElseIf Val(TxtDelQty3.text) <> 0 And i = 3 Then
'            .AddNew
'            NullValueChange rsAddon
'            !QtyEqsn = "00003"
'            !YearCode = gYearcode
'            !Branch = gBranch
'            !mainType = gMaintype
'            !SubType = gSubtype
'            !Type = gType
'            !Prefix = gPrefix
'            !srl = gSrl
'            If gSubtype = "OS" Then
'                !Code = FrmOrders.LblItemCode.Caption
'            Else
'                !Code = FrmIndent.cmbitemcode.text
'            End If
'            !DlyDate = Format(DTPdelDate3.Value, "dd-mmm-yyyy")
'            !Qty = Val(TxtDelQty3.text)
'            !TouchValue = GetTouchValue
'            !Authorise = "A00"
'            !Authids = gUser
'            !HWserial = gHWSerial
'            !HWserial2 = gHWSerial
'            !EnteredBy = gUser
'            !ContainerNo = TxtCno3.text
'            If gSubtype = "OS" Then
'                !Sno = FrmOrders.lblSno.Caption
'            Else
'                !Sno = FrmIndent.txtsno.text
'            End If
'            .Update
'        ElseIf Val(TxtDelQty4.text) <> 0 And i = 4 Then
'            .AddNew
'            NullValueChange rsAddon
'            !QtyEqsn = "00004"
'            !YearCode = gYearcode
'            !Branch = gBranch
'            !mainType = gMaintype
'            !SubType = gSubtype
'            !Type = gType
'            !Prefix = gPrefix
'            !srl = gSrl
'            If gSubtype = "OS" Then
'                !Code = FrmOrders.LblItemCode.Caption
'            Else
'                !Code = FrmIndent.cmbitemcode.text
'            End If
'            !DlyDate = Format(DTPdelDate4.Value, "dd-mmm-yyyy")
'            !Qty = Val(TxtDelQty4.text)
'            !TouchValue = GetTouchValue
'            !Authorise = "A00"
'            !Authids = gUser
'            !HWserial = gHWSerial
'            !HWserial2 = gHWSerial
'            !EnteredBy = gUser
'            !ContainerNo = TxtCno4.text
'            If gSubtype = "OS" Then
'                !Sno = FrmOrders.lblSno.Caption
'            Else
'                !Sno = FrmIndent.txtsno.text
'            End If
'            .Update
'        ElseIf Val(TxtDelQty5.text) <> 0 And i = 5 Then
'            .AddNew
'            NullValueChange rsAddon
'            !QtyEqsn = "00005"
'            !YearCode = gYearcode
'            !Branch = gBranch
'            !mainType = gMaintype
'            !SubType = gSubtype
'            !Type = gType
'            !Prefix = gPrefix
'            !srl = gSrl
'            If gSubtype = "OS" Then
'                !Code = FrmOrders.LblItemCode.Caption
'            Else
'                !Code = FrmIndent.cmbitemcode.text
'            End If
'            !DlyDate = Format(DTPdelDate5.Value, "dd-mmm-yyyy")
'            !Qty = Val(TxtDelQty5.text)
'            !TouchValue = GetTouchValue
'            !Authorise = "A00"
'            !Authids = gUser
'            !HWserial = gHWSerial
'            !HWserial2 = gHWSerial
'            !EnteredBy = gUser
'            !ContainerNo = TxtCno5.text
'            If gSubtype = "OS" Then
'                !Sno = FrmOrders.lblSno.Caption
'            Else
'                !Sno = FrmIndent.txtsno.text
'            End If
'            .Update
'        End If
'        Next
'        .Close
'    End With
'End Sub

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
        If Val(TxtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(TxtDelQty5.text) > Val(FrmIndent.txtQty.text) Then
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
        If Val(TxtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(TxtDelQty5.text) > Val(FrmIndent.txtQty.text) Then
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
        If Val(TxtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(TxtDelQty5.text) > Val(FrmIndent.txtQty.text) Then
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
        If Val(TxtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(TxtDelQty5.text) > Val(FrmIndent.txtQty.text) Then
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
        If Val(TxtDelQty1.text) + Val(TxtDelQty2.text) + Val(TxtDelQty3.text) + Val(TxtDelQty4.text) + Val(TxtDelQty5.text) > Val(FrmIndent.txtQty.text) Then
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
            .Open "Select * from " + mTempDelyAddon + " where Code='" + FrmIndent.cmbitemcode.text + "' And QtyEqsn = '" + FrmIndent.txtsno.text + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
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
                        txtNoofdays1.text = DateDiff("D", Format(FrmIndent.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                    End If
                ElseIf Val(rsAddon!Qty) <> 0 And i = 2 Then
                    DTPdelDate2.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    TxtDelQty2.text = Val(rsAddon!Qty)
                    If gSubtype = "OS" Then
                        TxtNoofdays2.text = DateDiff("D", Format(FrmOrders.lbldate.Caption, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                        TxtCno2.text = rsAddon!ContainerNo
                    Else
                        TxtNoofdays2.text = DateDiff("D", Format(FrmIndent.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                    End If
                ElseIf Val(rsAddon!Qty) <> 0 And i = 3 Then
                    DTPdelDate3.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    TxtDelQty3.text = Val(rsAddon!Qty)
                    If gSubtype = "OS" Then
                        TxtNoofdays3.text = DateDiff("D", Format(FrmOrders.lbldate.Caption, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                        TxtCno3.text = rsAddon!ContainerNo
                    Else
                        TxtNoofdays3.text = DateDiff("D", Format(FrmIndent.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                    End If
                ElseIf Val(rsAddon!Qty) <> 0 And i = 4 Then
                    DTPdelDate4.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    TxtDelQty4.text = Val(rsAddon!Qty)
                    If gSubtype = "OS" Then
                        TxtNoofdays4.text = DateDiff("D", Format(FrmOrders.lbldate.Caption, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                        TxtCno4.text = rsAddon!ContainerNo
                    Else
                        TxtNoofdays4.text = DateDiff("D", Format(FrmIndent.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                    End If
                ElseIf Val(rsAddon!Qty) <> 0 And i = 5 Then
                    DTPdelDate5.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    TxtDelQty5.text = Val(rsAddon!Qty)
                    If gSubtype = "OS" Then
                        TxtNoofdays5.text = DateDiff("D", Format(FrmOrders.lbldate.Caption, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                        TxtCno5.text = rsAddon!ContainerNo
                    Else
                        TxtNoofdays5.text = DateDiff("D", Format(FrmIndent.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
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

Public Sub TempSaveData()
    If gSubtype = "OS" Then gMaintype = "SL"
    If Val(TxtDelQty1.text) = 0 Then Exit Sub
    If gSubtype = "OS" Then
        CnnDatabase.Execute "Delete From " + mTempDelyAddon + " Where Code='" + FrmOrders.LblItemCode.Caption + "' And Sno = '" + FrmOrders.lblSno.Caption + "'"
    Else
        CnnDatabase.Execute "Delete From " + mTempDelyAddon + " Where Code='" + FrmIndent.cmbitemcode.text + "' And QtyEqsn = '" + FrmIndent.txtsno.text + "'"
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
                !mainType = "SL"
            Else
                If gSubtype = "MR" Then
                    !mainType = "IV"
                Else
                    !mainType = "PR"
                End If
            End If
            !SubType = gSubtype
            !Type = gType
            !Prefix = gPrefix
            !srl = gSrl
            If gSubtype = "OS" Then
                !Code = FrmOrders.LblItemCode.Caption
            Else
                !Code = FrmIndent.cmbitemcode.text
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
                !Sno = FrmIndent.txtsno.text
            End If
            .Update
        ElseIf Val(TxtDelQty2.text) <> 0 And i = 2 Then
            .AddNew
            NullValueChange rsAddon
            !QtyEqsn = "00002"
            !YearCode = gYearcode
            !Branch = gBranch
            !mainType = gMaintype
            !SubType = gSubtype
            !Type = gType
            !Prefix = gPrefix
            !srl = gSrl
            
            If gSubtype = "OS" Then
                !Code = FrmOrders.LblItemCode.Caption
            Else
                !Code = FrmIndent.cmbitemcode.text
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
                !Sno = FrmIndent.txtsno.text
            End If
            .Update
        ElseIf Val(TxtDelQty3.text) <> 0 And i = 3 Then
            .AddNew
            NullValueChange rsAddon
            !QtyEqsn = "00003"
            !YearCode = gYearcode
            !Branch = gBranch
            !mainType = gMaintype
            !SubType = gSubtype
            !Type = gType
            !Prefix = gPrefix
            !srl = gSrl
            If gSubtype = "OS" Then
                !Code = FrmOrders.LblItemCode.Caption
            Else
                !Code = FrmIndent.cmbitemcode.text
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
                !Sno = FrmIndent.txtsno.text
            End If
            .Update
        ElseIf Val(TxtDelQty4.text) <> 0 And i = 4 Then
            .AddNew
            NullValueChange rsAddon
            !QtyEqsn = "00004"
            !YearCode = gYearcode
            !Branch = gBranch
            !mainType = gMaintype
            !SubType = gSubtype
            !Type = gType
            !Prefix = gPrefix
            !srl = gSrl
            If gSubtype = "OS" Then
                !Code = FrmOrders.LblItemCode.Caption
            Else
                !Code = FrmIndent.cmbitemcode.text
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
                !Sno = FrmIndent.txtsno.text
            End If
            .Update
        ElseIf Val(TxtDelQty5.text) <> 0 And i = 5 Then
            .AddNew
            NullValueChange rsAddon
            !QtyEqsn = "00005"
            !YearCode = gYearcode
            !Branch = gBranch
            !mainType = gMaintype
            !SubType = gSubtype
            !Type = gType
            !Prefix = gPrefix
            !srl = gSrl
            If gSubtype = "OS" Then
                !Code = FrmOrders.LblItemCode.Caption
            Else
                !Code = FrmIndent.cmbitemcode.text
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
                !Sno = FrmIndent.txtsno.text
            End If
            .Update
        End If
        Next
        .Close
    End With
End Sub

Public Sub EditData()
    Dim rsAddon As New ADODB.Recordset
    With rsAddon
        If gSubtype = "OS" Then
            .Open "Select * from DlySchedule where Branch = '" + gBranch + "' And YearCode='" + gYearcode + "' And Type = '" + gType + "' And Prefix = '" + gPrefix + "' And Srl = '" + gSrl + "' And Code='" + FrmOrders.LblItemCode.Caption + "' And SNo ='" + FrmOrders.lblSno.Caption + "' ", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        Else
            .Open "Select * from " + mTempDelyAddon + " where Code='" + FrmIndent.cmbitemcode.text + "' And QtyEqsn = '" + FrmIndent.txtsno.text + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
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
                        txtNoofdays1.text = DateDiff("D", Format(FrmIndent.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                    End If
                ElseIf Val(rsAddon!Qty) <> 0 And i = 2 Then
                    DTPdelDate2.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    TxtDelQty2.GetData Val(rsAddon!Qty)
                    If gSubtype = "OS" Then
                        TxtNoofdays2.text = DateDiff("D", Format(FrmOrders.lbldate.Caption, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                        TxtCno2.text = rsAddon!ContainerNo
                    Else
                        TxtNoofdays2.text = DateDiff("D", Format(FrmIndent.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                    End If
                ElseIf Val(rsAddon!Qty) <> 0 And i = 3 Then
                    DTPdelDate3.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    TxtDelQty3.GetData Val(rsAddon!Qty)
                    If gSubtype = "OS" Then
                        TxtNoofdays3.text = DateDiff("D", Format(FrmOrders.lbldate.Caption, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                        TxtCno3.text = rsAddon!ContainerNo
                    Else
                        TxtNoofdays3.text = DateDiff("D", Format(FrmIndent.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                    End If
                ElseIf Val(rsAddon!Qty) <> 0 And i = 4 Then
                    DTPdelDate4.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    TxtDelQty4.GetData Val(rsAddon!Qty)
                    If gSubtype = "OS" Then
                        TxtNoofdays4.text = DateDiff("D", Format(FrmOrders.lbldate.Caption, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                        TxtCno4.text = rsAddon!ContainerNo
                    Else
                        TxtNoofdays4.text = DateDiff("D", Format(FrmIndent.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                    End If
                ElseIf Val(rsAddon!Qty) <> 0 And i = 5 Then
                    DTPdelDate5.Value = Format(rsAddon!DlyDate, "dd-mmm-yyyy")
                    TxtDelQty5.GetData Val(rsAddon!Qty)
                    If gSubtype = "OS" Then
                        TxtNoofdays5.text = DateDiff("D", Format(FrmOrders.lbldate.Caption, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
                        TxtCno5.text = rsAddon!ContainerNo
                    Else
                        TxtNoofdays5.text = DateDiff("D", Format(FrmIndent.DateDoc.mDocDate, "dd-mmm-yyyy"), Format(rsAddon!DlyDate, "dd-mmm-yyyy"))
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

