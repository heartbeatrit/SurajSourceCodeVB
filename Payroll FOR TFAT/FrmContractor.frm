VERSION 5.00
Object = "{143BC727-C2E3-11D3-8405-008048CACFAA}#1.1#0"; "Etched.ocx"
Object = "{4FA875B7-EC86-11D4-91BA-000021F158E4}#1.0#0"; "NumberC.ocx"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmContractor 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6690
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   6540
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6690
   ScaleWidth      =   6540
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox TxtRateAbove 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5280
      Locked          =   -1  'True
      TabIndex        =   32
      Top             =   3240
      Width           =   975
   End
   Begin VB.TextBox txtRate 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5280
      Locked          =   -1  'True
      TabIndex        =   30
      Top             =   2760
      Width           =   975
   End
   Begin VB.ComboBox CmbLocation 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0FF&
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      ItemData        =   "FrmContractor.frx":0000
      Left            =   2040
      List            =   "FrmContractor.frx":0002
      TabIndex        =   12
      Top             =   2280
      Width           =   4335
   End
   Begin VB.ComboBox CmbContractor 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0FF&
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      ItemData        =   "FrmContractor.frx":0004
      Left            =   2040
      List            =   "FrmContractor.frx":0006
      TabIndex        =   11
      Top             =   1800
      Width           =   4335
   End
   Begin VB.ComboBox dbcYr 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0FF&
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      ItemData        =   "FrmContractor.frx":0008
      Left            =   2025
      List            =   "FrmContractor.frx":0078
      TabIndex        =   8
      Text            =   "Combo1"
      Top             =   1320
      Width           =   1095
   End
   Begin VB.ComboBox dbcMonth 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0FF&
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      ItemData        =   "FrmContractor.frx":0154
      Left            =   2055
      List            =   "FrmContractor.frx":017C
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   840
      Width           =   795
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H0085FAF1&
      FillColor       =   &H00FDDCA4&
      ForeColor       =   &H80000008&
      Height          =   560
      Left            =   0
      ScaleHeight     =   525
      ScaleWidth      =   8985
      TabIndex        =   0
      Top             =   0
      Width           =   9015
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   6000
         TabIndex        =   1
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "FrmContractor.frx":01BC
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   724676
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Contractor Days Entry"
         BeginProperty Font 
            Name            =   "Trebuchet MS"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   120
         TabIndex        =   2
         Top             =   105
         Width           =   4215
      End
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   5295
      TabIndex        =   3
      Top             =   6120
      Width           =   1095
      _ExtentX        =   0
      _ExtentY        =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmContractor.frx":097A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   724690
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   4200
      TabIndex        =   4
      Top             =   6120
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      Caption         =   "&Save"
      Picture         =   "FrmContractor.frx":1138
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   724690
   End
   Begin XButtons.XButton XButton2 
      Height          =   465
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      Caption         =   "&Save"
      Picture         =   "FrmContractor.frx":168A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   724690
   End
   Begin Etched.EtchedLine EtchedLine1 
      Height          =   30
      Index           =   0
      Left            =   0
      TabIndex        =   6
      Top             =   6000
      Width           =   7785
      _ExtentX        =   13732
      _ExtentY        =   53
   End
   Begin Numbers.NumberC txtPresent 
      Height          =   375
      Left            =   2040
      TabIndex        =   17
      Top             =   3960
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   661
      Decimals        =   1
      CheckRange      =   -1  'True
      HighValue       =   "999999"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Trebuchet MS"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Appearance      =   0
      BackColor       =   16772846
   End
   Begin Numbers.NumberC txtAbsent 
      Height          =   375
      Left            =   2040
      TabIndex        =   20
      Top             =   4440
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   661
      Decimals        =   1
      CheckRange      =   -1  'True
      HighValue       =   "999999"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Trebuchet MS"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Appearance      =   0
      BackColor       =   16772846
   End
   Begin Numbers.NumberC TxtActualDays 
      Height          =   375
      Left            =   3600
      TabIndex        =   21
      Top             =   4440
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   661
      Decimals        =   1
      CheckRange      =   -1  'True
      HighValue       =   "999999"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Trebuchet MS"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Appearance      =   0
      BackColor       =   16772846
   End
   Begin Numbers.NumberC TxtPCommission 
      Height          =   375
      Left            =   2040
      TabIndex        =   24
      Top             =   4920
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   661
      Decimals        =   1
      CheckRange      =   -1  'True
      HighValue       =   "999999"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Trebuchet MS"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Appearance      =   0
      BackColor       =   16772846
   End
   Begin Numbers.NumberC TxtACommission 
      Height          =   375
      Left            =   2040
      TabIndex        =   25
      Top             =   5400
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   661
      Decimals        =   1
      CheckRange      =   -1  'True
      HighValue       =   "999999"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Trebuchet MS"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Appearance      =   0
      BackColor       =   16772846
   End
   Begin Numbers.NumberC TxtCommission 
      Height          =   375
      Left            =   3600
      TabIndex        =   26
      Top             =   5400
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   661
      Decimals        =   1
      CheckRange      =   -1  'True
      HighValue       =   "999999"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Trebuchet MS"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Appearance      =   0
      BackColor       =   16772846
   End
   Begin XButtons.XButton cmdRefresh 
      Height          =   390
      Left            =   2040
      TabIndex        =   28
      ToolTipText     =   "click (of F5) to Refresh Calculations after Selecting Employee "
      Top             =   2760
      Width           =   1125
      _ExtentX        =   1984
      _ExtentY        =   688
      Caption         =   "&Refresh"
      Picture         =   "FrmContractor.frx":1BDC
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Trebuchet MS"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   724690
   End
   Begin VB.Label lblEmp 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0C0FF&
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2040
      TabIndex        =   33
      Top             =   3360
      Width           =   615
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Above 100 Rate"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   11
      Left            =   3600
      TabIndex        =   31
      Top             =   3240
      Width           =   1380
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Rate"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   10
      Left            =   3600
      TabIndex        =   29
      Top             =   2760
      Width           =   405
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Commission"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   9
      Left            =   3600
      TabIndex        =   27
      Top             =   4920
      Width           =   1065
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "A.Commission  :-"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   8
      Left            =   240
      TabIndex        =   23
      Top             =   5400
      Width           =   1530
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "P.Commission  :-"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   7
      Left            =   240
      TabIndex        =   22
      Top             =   4920
      Width           =   1515
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "A Days             :-"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   6
      Left            =   240
      TabIndex        =   19
      Top             =   4440
      Width           =   1515
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Days"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   5
      Left            =   3600
      TabIndex        =   18
      Top             =   3960
      Width           =   405
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "P Days             :-"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   4
      Left            =   240
      TabIndex        =   16
      Top             =   3960
      Width           =   1500
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Location          :-"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   3
      Left            =   240
      TabIndex        =   15
      Top             =   2280
      Width           =   1500
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Contractor       :-"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   2
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   1500
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Contractor       :-"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   1
      Left            =   240
      TabIndex        =   13
      Top             =   1800
      Width           =   1500
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Select Year      :-"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   31
      Left            =   240
      TabIndex        =   10
      Top             =   1320
      Width           =   1485
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Select Month    :-"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   0
      Left            =   255
      TabIndex        =   9
      Top             =   840
      Width           =   1515
   End
End
Attribute VB_Name = "FrmContractor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CmbContractor_Click()
    txtRate.Text = GetRate(CmbContractor.Text)
    TxtRateAbove.Text = GetRateAbove(CmbContractor.Text)
End Sub

Private Sub CmbContractor_LostFocus()
    txtRate.Text = GetRate(CmbContractor.Text)
    TxtRateAbove.Text = GetRateAbove(CmbContractor.Text)
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdRefresh_Click()
    Dim mRecordSetNew As New ADODB.Recordset, mRs As New ADODB.Recordset
    Dim mStr As String
    mStr = "Select  * From ContractorComm Where Month = '" + dbcMonth.Text + "' And Year = '" + dbcYr.Text + "' And Contractor = '" + CmbContractor.Text + "' And Location = '" + CmbLocation.Text + "'"
    mRecordSetNew.Open mStr, Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
    If mRecordSetNew.EOF <> True Then
        
        txtPresent.Text = mRecordSetNew.Fields("PresentDays")
        txtAbsent.Text = mRecordSetNew.Fields("AbsentDays")
        TxtActualDays.Text = mRecordSetNew.Fields("ActualDays")
        TxtPCommission.Text = mRecordSetNew.Fields("PCommission")
        TxtACommission.Text = mRecordSetNew.Fields("ACommission")
        TxtCommission.Text = mRecordSetNew.Fields("Commission")
        txtRate.Text = mRecordSetNew.Fields("Rate")
        TxtRateAbove.Text = mRecordSetNew.Fields("RateExtra")
        
    ElseIf Val(TxtPCommission.Text) = 0 Then
        'Change from 15% to 16% on date 01-Mar-2016
        If Val(txtRate.Text) = 0 Then
            mStr = "Select Addon@E.F005 as Contractor,Addon@E.F007 as Location,Sum(H.Days) as TotalDuty,0 as LessDuty," _
                       & " Sum(H.Days)-0 as Duty,Sum(H.Days)*16 as AcComm," _
                       & " 0*16 as LessComm,(Sum(Days)*16)-0*16 as Commission" _
                       & " From Hourlyatten H" _
                       & " Inner Join Employee E on H.EmpID = E.EmpID" _
                       & " Inner Join AddOn@E on AddOn@E.Code = E.EmpID " _
                       & " Where Left(dateName(m,adate),3) ='" + dbcMonth.Text + "' And YEAR(Adate) = '" + dbcYr.Text + "'" _
                       & " And addon@E.F005 ='" + CmbContractor.Text + "' And Addon@E.F007 = '" + CmbLocation.Text + "'" _
                       & " Group By Addon@E.F007,Addon@E.F005"
        Else
            mStr = "Select Addon@E.F005 as Contractor,Addon@E.F007 as Location,Sum(H.Days) as TotalDuty,0 as LessDuty," _
                       & " Sum(H.Days)-0 as Duty,Sum(H.Days)*" & Val(txtRate.Text) & " as AcComm," _
                       & " 0*" & Val(txtRate.Text) & " as LessComm,(Sum(Days)*" & Val(txtRate.Text) & ")-0*" & Val(txtRate.Text) & " as Commission," _
                       & " ISNULL((Select count(*) From Monthly M Where M.EmpID = H.EmpID And Left(dateName(m,M.Mondate),3) ='" + dbcMonth.Text + "' And YEAR(M.Mondate) = '" + dbcYr.Text + "'),0) as Emp " _
                       & " into TmpCont From Hourlyatten H" _
                       & " Inner Join Employee E on H.EmpID = E.EmpID" _
                       & " Inner Join AddOn@E on AddOn@E.Code = E.EmpID " _
                       & " Where Left(dateName(m,adate),3) ='" + dbcMonth.Text + "' And YEAR(Adate) = '" + dbcYr.Text + "'" _
                       & " And addon@E.F005 ='" + CmbContractor.Text + "' And Addon@E.F007 = '" + CmbLocation.Text + "'" _
                       & " Group By Addon@E.F007,Addon@E.F005,H.Empid"
              Xmain.gsDbDbf.Execute mStr
              
             mStr = " Select Contractor,Location,SUM(TotalDuty) as TotalDuty,Sum(LessDuty) as LessDuty,Sum(Duty) as Duty, " _
                & " 0 as AcComm,0 as LessComm,0 as Commission,SUM(Emp) as Emp into TmpCont1 From TmpCont  group By Contractor,Location "
                
                Xmain.gsDbDbf.Execute mStr
                
             mStr = "Select Contractor,Location,TotalDuty,LessDuty,Duty,SUM(Case When Emp>100 then TotalDuty*val(" & TxtRateAbove.Text & ") Else 0 End) as Above100," _
                & " SUM(Case When Emp<=100 then TotalDuty*val(" & txtRate.Text & ") Else 0 End) as Comm100,0 as AcComm,0 as LessComm,0 as Commission from TmpCont1 "
   
        End If
        
        mRs.Open mStr, Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
        If mRs.EOF <> True Then
            txtPresent.Text = mRs.Fields("TotalDuty")
            txtAbsent.Text = mRs.Fields("LessDuty")
            TxtActualDays.Text = mRs.Fields("Duty")
            TxtPCommission.Text = mRs.Fields("AcComm")
            TxtACommission.Text = mRs.Fields("LessComm")
            TxtCommission.Text = mRs.Fields("Commission")
        End If
        mRs.Close
    Else
        TxtPCommission.Text = 0
        TxtACommission.Text = 0
        TxtCommission.Text = 0
        txtAbsent.Text = 0
        txtPresent.Text = 0
        TxtActualDays.Text = 0
    End If
    mRecordSetNew.Close
End Sub

Private Sub cmdSave_Click()
    If dbcMonth.Text = "" Then
        MsgBox "Month not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If dbcYr.Text = "" Then
        MsgBox "Year not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If CmbContractor.Text = "" Then
        MsgBox "Contractor not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If CmbLocation.Text = "" Then
        MsgBox "Location not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
      Dim rsAtten As New ADODB.Recordset
      OpenRsAdd rsAtten, "ContractorComm"
            With rsAtten
                .AddNew
                NullValueCheck rsAtten
                !Month = dbcMonth.Text
                !Year = dbcYr.Text
                !Contractor = CmbContractor.Text
                !Location = CmbLocation.Text
                !PCommission = TxtPCommission.Text
                !ACommission = TxtACommission.Text
                !Commission = TxtCommission.Text
                !PresentDays = txtPresent.Text
                !AbsentDays = txtAbsent.Text
                !ActualDays = TxtActualDays.Text
                !Rate = Val(txtRate.Text)
                !RateAbove = Val(TxtRateAbove.Text)
                
                .Update
                'Next
            End With
       rsAtten.Close
       CmbContractor.Text = ""
       CmbLocation.Text = ""
       TxtPCommission.Text = 0
       TxtACommission.Text = 0
       TxtCommission.Text = 0
       txtPresent.Text = 0
       txtAbsent.Text = 0
       txtRate.Text = 0
       TxtRateAbove.Text = 0
       TxtActualDays.Text = 0
End Sub
Private Sub Form_Load()
    Dim Cnndatabase As New ADODB.Connection
    dbcMonth.ListIndex = Month(Date) - 1
    dbcYr.Text = Year(Date)
    Cnndatabase = Xmain.gsDbDbf
    Dim mRecordSet As New ADODB.Recordset
    'Contractor Add
    mRecordSet.Open "Select Distinct Dft From Addons Where Subtype ='@E' And Fld = 'F005' And Branch ='HO0000'", Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
    If mRecordSet.EOF <> True Then
        Do While mRecordSet.EOF <> True
            CmbContractor.AddItem mRecordSet.Fields(0)
            mRecordSet.MoveNext
        Loop
    End If
    mRecordSet.Close
    'Location add
    mRecordSet.Open "Select Distinct Dft From Addons Where Subtype ='@E' And Fld = 'F007' And Branch ='HO0000'", Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
    If mRecordSet.EOF <> True Then
        Do While mRecordSet.EOF <> True
            CmbLocation.AddItem mRecordSet.Fields(0)
            mRecordSet.MoveNext
        Loop
    End If
    mRecordSet.Close
    'Create Table Contractor Comm
    Dim mSqlStr As String
    If FindValue("Select isnull(Name,'') from Sysobjects Where name = 'ContractorComm'") = "" Then
        mSqlStr = "Create Table ContractorComm (Month Varchar(10),Year Varchar(10),Contractor Varchar(100)," _
                & "Location Varchar(100),Presentdays Int, AbsentDays Int," _
                & "ActualDays Int,Pcommission Float,Acommission Float,Commission Float)"
        Xmain.gsDbDbf.Execute mSqlStr
    End If
    
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'ContractorComm' And Column_Name='Rate'") = "" Then
       Xmain.gsDbDbf.Execute "Alter Table ContractorComm Add Rate Money"
       Xmain.gsDbDbf.Execute "Update ContractorComm Set Rate = 0 "
    End If
    
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'ContractorComm' And Column_Name='RateExtra'") = "" Then
       Xmain.gsDbDbf.Execute "Alter Table ContractorComm Add RateExtra Money"
       Xmain.gsDbDbf.Execute "Update ContractorComm Set RateExtra = 0 "
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'ContractorComm' And Column_Name='Amt100'") = "" Then
       Xmain.gsDbDbf.Execute "Alter Table ContractorComm Add Amt100 Money"
       Xmain.gsDbDbf.Execute "Update ContractorComm Set Amt100 = 0 "
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'ContractorComm' And Column_Name='Amt100Above'") = "" Then
       Xmain.gsDbDbf.Execute "Alter Table ContractorComm Add Amt100Above Money"
       Xmain.gsDbDbf.Execute "Update ContractorComm Set Amt100Above = 0 "
    End If
End Sub
Private Sub txtAbsent_LostFocus()
    If Val(txtPresent.Text) < Val(txtAbsent.Text) Then
        txtAbsent.SetFocus
        Exit Sub
    End If
    TxtActualDays.Text = Val(txtPresent.Text) - Val(txtAbsent.Text)
    If Val(txtRate.Text) = 0 Then
        TxtACommission.Text = Val(txtAbsent.Text) * 16
    Else
        TxtACommission.Text = Val(txtAbsent.Text) * Val(txtRate.Text)
    End If
    TxtACommission_LostFocus
End Sub
Private Sub TxtACommission_LostFocus()
    If Val(TxtPCommission.Text) < Val(TxtACommission.Text) Then
        TxtACommission.SetFocus
        Exit Sub
    End If
    TxtCommission.Text = Val(TxtPCommission.Text) - Val(TxtACommission.Text)
End Sub
Public Function OpenRsAdd(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
    On Error Resume Next
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), Xmain.gsDbDbf, adOpenKeyset, adLockPessimistic, adCmdText
End Function

Public Function NullValueCheck(xdatabase As ADODB.Recordset)
    Dim i As Integer
    For i = 0 To xdatabase.Fields.Count - 1
        'Debug.Print CStr(xdatabase.Fields(i).Type) + "  " + xdatabase.Fields(i).Name
        If (xdatabase.Fields(i).Value = Empty Or IsNull(xdatabase.Fields(i).Value) = True) And InStr(UCase(xdatabase.Fields(i).Name), "KEY") = 0 Then
            If xdatabase.Fields(i).Type = 200 Then  'varchar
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
            ElseIf xdatabase.Fields(i).Type = 17 Then 'TinyInt
                xdatabase.Fields(i) = 0
            End If
        End If
        
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL" Then xdatabase.Fields(i).Value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL2" Then xdatabase.Fields(i).Value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "AUTHIDS" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "AUTHORISE" Then xdatabase.Fields(i).Value = "A00"
        If UCase(xdatabase.Fields(i).Name) = "ENTEREDBY" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "BRANCH" Then xdatabase.Fields(i).Value = gBranch
        If UCase(xdatabase.Fields(i).Name) = "TOUCHVALUE" Then xdatabase.Fields(i).Value = TouchValueGet
    Next
End Function


