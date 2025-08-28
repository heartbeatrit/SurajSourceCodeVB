VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmGRNAddon 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   8505
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   12690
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
   ScaleHeight     =   8505
   ScaleWidth      =   12690
   Begin VB.TextBox txtF154 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   3120
      TabIndex        =   58
      Top             =   7320
      Width           =   3255
   End
   Begin VB.TextBox txtF003 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   3120
      TabIndex        =   49
      Top             =   3000
      Width           =   3255
   End
   Begin VB.TextBox txtF002 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   3120
      TabIndex        =   48
      Top             =   2520
      Width           =   3255
   End
   Begin VB.TextBox txtF144 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   8640
      TabIndex        =   47
      Top             =   6840
      Width           =   3855
   End
   Begin VB.TextBox txtF143 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   8640
      TabIndex        =   46
      Top             =   6360
      Width           =   3855
   End
   Begin VB.TextBox txtF142 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   8640
      TabIndex        =   45
      Top             =   5880
      Width           =   3855
   End
   Begin VB.TextBox txtF141 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   8640
      TabIndex        =   44
      Top             =   5400
      Width           =   3855
   End
   Begin VB.TextBox txtF140 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   8640
      TabIndex        =   43
      Top             =   4920
      Width           =   3855
   End
   Begin VB.TextBox txtF139 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   8640
      TabIndex        =   42
      Top             =   4440
      Width           =   3855
   End
   Begin VB.TextBox txtF138 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   8640
      TabIndex        =   41
      Top             =   3960
      Width           =   3855
   End
   Begin VB.TextBox txtF130 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   8640
      TabIndex        =   40
      Top             =   3480
      Width           =   3855
   End
   Begin VB.TextBox txtF127 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   8640
      TabIndex        =   39
      Top             =   2520
      Width           =   3855
   End
   Begin VB.TextBox txtF126 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   8640
      TabIndex        =   38
      Top             =   2040
      Width           =   3855
   End
   Begin VB.TextBox txtF125 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   3120
      TabIndex        =   37
      Top             =   6840
      Width           =   3255
   End
   Begin VB.TextBox txtF124 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   3120
      TabIndex        =   36
      Top             =   6360
      Width           =   3255
   End
   Begin VB.TextBox txtF009 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   3120
      TabIndex        =   35
      Top             =   5880
      Width           =   3255
   End
   Begin VB.TextBox txtF008 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   3120
      TabIndex        =   34
      Top             =   5400
      Width           =   3255
   End
   Begin VB.TextBox txtF007 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   3120
      TabIndex        =   33
      Top             =   4920
      Width           =   3255
   End
   Begin VB.TextBox txtF006 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   3120
      TabIndex        =   32
      Top             =   4440
      Width           =   3255
   End
   Begin VB.TextBox txtF005 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   3120
      TabIndex        =   31
      Top             =   3960
      Width           =   3255
   End
   Begin VB.TextBox txtF004 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   3120
      TabIndex        =   30
      Top             =   3480
      Width           =   3255
   End
   Begin VB.TextBox txtF001 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   3120
      TabIndex        =   29
      Top             =   2040
      Width           =   3255
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "Docdate"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   6975
      Begin VB.OptionButton OptUnAuth 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Unauthorized"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   2400
         TabIndex        =   56
         Top             =   840
         Width           =   1815
      End
      Begin VB.OptionButton OptAuthorise 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Authorized"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   840
         TabIndex        =   55
         Top             =   840
         Value           =   -1  'True
         Width           =   1815
      End
      Begin MSComCtl2.DTPicker txtDateFrom 
         Height          =   375
         Left            =   840
         TabIndex        =   50
         Top             =   360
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
         Format          =   175964161
         CurrentDate     =   40985
      End
      Begin MSComCtl2.DTPicker txtDateTo 
         Height          =   375
         Left            =   2760
         TabIndex        =   51
         Top             =   360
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
         Format          =   175964161
         CurrentDate     =   40985
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "From"
         Height          =   615
         Left            =   240
         TabIndex        =   53
         Top             =   360
         Width           =   615
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "To"
         Height          =   255
         Left            =   2400
         TabIndex        =   52
         Top             =   360
         Width           =   255
      End
   End
   Begin VB.CommandButton cmdData 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Pick GRN"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   7200
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   1200
      Width           =   1215
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   11565
      TabIndex        =   2
      Top             =   7920
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmGRNAddon.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2887296
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   10440
      TabIndex        =   3
      Top             =   7920
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmGRNAddon.frx":055A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2887296
   End
   Begin XButtons.XButton cmdexit 
      Height          =   525
      Left            =   12120
      TabIndex        =   4
      Top             =   0
      Width           =   510
      _ExtentX        =   900
      _ExtentY        =   926
      ForeColor       =   0
      ImageLeft       =   7
      Picture         =   "FrmGRNAddon.frx":0AB4
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2887296
   End
   Begin VB.Label lblf154 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F154"
      Height          =   210
      Left            =   240
      TabIndex        =   57
      Top             =   7320
      Width           =   405
   End
   Begin VB.Label lblLink 
      BackStyle       =   0  'Transparent
      Caption         =   "Link"
      Height          =   375
      Left            =   8880
      TabIndex        =   54
      Top             =   1320
      Width           =   735
   End
   Begin VB.Label lblf144 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F144"
      Height          =   210
      Left            =   6720
      TabIndex        =   28
      Top             =   6840
      Width           =   405
   End
   Begin VB.Label lblf143 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F143"
      Height          =   210
      Left            =   6720
      TabIndex        =   27
      Top             =   6360
      Width           =   405
   End
   Begin VB.Label lblf142 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F142"
      Height          =   210
      Left            =   6720
      TabIndex        =   26
      Top             =   5880
      Width           =   405
   End
   Begin VB.Label lblf141 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F141"
      Height          =   210
      Left            =   6720
      TabIndex        =   25
      Top             =   5400
      Width           =   405
   End
   Begin VB.Label lblf140 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F140"
      Height          =   210
      Left            =   6720
      TabIndex        =   24
      Top             =   4920
      Width           =   405
   End
   Begin VB.Label lblf139 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F139"
      Height          =   210
      Left            =   6720
      TabIndex        =   23
      Top             =   4440
      Width           =   405
   End
   Begin VB.Label lblf138 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F138"
      Height          =   210
      Left            =   6720
      TabIndex        =   22
      Top             =   3960
      Width           =   405
   End
   Begin VB.Label lblf130 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F130"
      Height          =   210
      Left            =   6720
      TabIndex        =   21
      Top             =   3480
      Width           =   405
   End
   Begin VB.Label lblf127 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F127"
      Height          =   210
      Left            =   6720
      TabIndex        =   20
      Top             =   2520
      Width           =   405
   End
   Begin VB.Label lblf126 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F126"
      Height          =   210
      Left            =   6720
      TabIndex        =   19
      Top             =   2040
      Width           =   405
   End
   Begin VB.Label lblf125 
      BackStyle       =   0  'Transparent
      Caption         =   "F125"
      Height          =   210
      Left            =   240
      TabIndex        =   18
      Top             =   6840
      Width           =   2500
   End
   Begin VB.Label lblF124 
      BackStyle       =   0  'Transparent
      Caption         =   "F124"
      Height          =   210
      Left            =   240
      TabIndex        =   17
      Top             =   6360
      Width           =   2500
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblf009 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "9"
      Height          =   210
      Left            =   240
      TabIndex        =   16
      Top             =   5880
      Width           =   3500
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblf008 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "8"
      Height          =   210
      Left            =   240
      TabIndex        =   15
      Top             =   5400
      Width           =   2500
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblf007 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "7"
      Height          =   210
      Left            =   240
      TabIndex        =   14
      Top             =   4920
      Width           =   2500
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblf006 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "6"
      Height          =   210
      Left            =   240
      TabIndex        =   13
      Top             =   4440
      Width           =   2500
      WordWrap        =   -1  'True
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Addon 1"
      Height          =   210
      Left            =   0
      TabIndex        =   12
      Top             =   0
      Width           =   705
   End
   Begin VB.Label lblf005 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "5"
      Height          =   210
      Left            =   240
      TabIndex        =   11
      Top             =   3960
      Width           =   2500
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblf004 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "4"
      Height          =   210
      Left            =   240
      TabIndex        =   10
      Top             =   3480
      Width           =   2500
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblf003 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "3"
      Height          =   210
      Left            =   240
      TabIndex        =   9
      Top             =   3000
      Width           =   2500
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblf002 
      BackStyle       =   0  'Transparent
      Caption         =   "Addon 2"
      Height          =   210
      Left            =   240
      TabIndex        =   8
      Top             =   2520
      Width           =   2625
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblF001 
      BackStyle       =   0  'Transparent
      Caption         =   "Addon 1"
      Height          =   210
      Left            =   240
      TabIndex        =   7
      Top             =   2040
      Width           =   2625
      WordWrap        =   -1  'True
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "GRN Addons Update"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   285
      Left            =   120
      TabIndex        =   6
      Top             =   120
      Width           =   2475
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      Height          =   765
      Left            =   0
      Top             =   7800
      Width           =   12735
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      Height          =   525
      Left            =   0
      Top             =   0
      Width           =   12735
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Gate Pass Entry"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   100
      Width           =   2055
   End
End
Attribute VB_Name = "FrmGRNAddon"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdData_Click()
    cmdSave.Enabled = True
    Dim mPartycode As String
        mPickFrom = "GRN"
        With frmpickdata
            Dim mAuth As String
            mAuth = IIf(OptAuthorise.Value = True, "A", "N")
            
            .mRepStr = "Select YearCode+Type+Prefix+Srl as Link,Srl,Docdate,Master.Name as Party,Billnumber from Purchase as a"
            .mRepStr = frmpickdata.mRepStr + " inner join master on master.code=a.Code"
            .mRepStr = frmpickdata.mRepStr + " where a.type in ('GRI','GRM','GSM','GII','GSO','OGW') And a.Subtype='IC' And a.Docdate between '" + Format(txtDateFrom.Value, "DD-MMM-YYYY") + "' and '" + Format(txtDateTo.Value, "DD-MMM-YYYY") + "' and left(A.Authorise,1) = '" + mAuth + "' And A.BRanch = '" + gBranch + "'"
            .mRepStr = frmpickdata.mRepStr + " order by a.docdate,a.srl"
            .lblheading.Caption = "Pick From GRN"
            .mlinkdocno = ""
            .mMultiSelect = False
            .Show vbModal
            If .mlinkdocno <> "" Then
                Dim mlinkdocno As String, mOType As String, mOYearCode As String, mOPrefix As String, mOSrl As String
                mlinkdocno = frmpickdata.mlinkdocno
                If mlinkdocno = "" Then Exit Sub
                Dim rspick As New ADODB.Recordset
                rspick.CursorLocation = adUseClient
                Dim i As Integer, n As Integer
                Dim mRs As New ADODB.Recordset
                    rspick.Open "Select Yearcode+Type+Prefix+srl as Link,* from AddonIC where yearcode+type+prefix+srl  = '" + mlinkdocno + "' and Branch='" + gBranch + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
                    n = 1
                    If rspick.EOF <> True Then
                        Do While rspick.EOF <> True
                            txtF001.text = rspick!F001
                            txtF002.text = rspick!F002
                            txtF003.text = rspick!F003
                            txtF004.text = rspick!F004
                            txtF005.text = rspick!F005
                            txtF006.text = rspick!F006
                            txtF007.text = rspick!F007
                            txtF008.text = rspick!F008
                            txtF009.text = rspick!F009
                            txtF124.text = rspick!F124
                            txtF125.text = rspick!F125
                            txtF126.text = rspick!F126
                            txtF127.text = rspick!F127
                            txtF130.text = rspick!F130
                            txtF138.text = rspick!F138
                            txtF139.text = rspick!F139
                            txtF140.text = rspick!F140
                            txtF141.text = rspick!F141
                            txtF142.text = rspick!F142
                            txtF143.text = rspick!F143
                            txtF144.text = rspick!F144
                          
                            txtF154.text = rspick!F154
                           
                            lblLink.Caption = rspick!Link
                            rspick.MoveNext
                        Loop
                    End If
                    rspick.Close
            Else
            End If
        End With
        Unload frmpickdata
End Sub
Private Sub cmdExit_Click()
    Unload frmpickdata
    Unload frmmain
    Unload Me
End Sub
Private Sub cmdsave_Click()
   ' On Error Resume Next
    If lblLink.Caption <> "Link" Then
       mStr = "Update AddonIC Set F001 = '" + txtF001.text + "',F002 = '" + txtF002.text + "',F003 = '" + txtF004.text + "'," _
              & "F005 = '" + txtF005.text + "',F006 = '" + txtF006.text + "',F007 = '" + txtF007.text + "'," _
              & "F008 = '" + txtF008.text + "',F009 = '" + txtF009.text + "',F124 = '" + txtF124.text + "'," _
              & "F125 = '" + txtF125.text + "',F126 = '" + txtF126.text + "',F127 = '" + txtF127.text + "'," _
              & "F130 = '" + txtF130.text + "',F138 = '" + txtF138.text + "',F139 = '" + txtF139.text + "'," _
              & "F140 = '" + txtF140.text + "',F141 = '" + txtF141.text + "',F142 = '" + txtF142.text + "'," _
              & "F143 = '" + txtF143.text + "',F144 = '" + txtF144.text + "',F154='" + Format(txtF154.text, "DD/MM/YYYY") + "' " _
              & " Where Branch ='" + gBranch + "' and yearcode+type+prefix+srl = '" + lblLink.Caption + "'"
              
              CnnDatabase.Execute mStr
    End If
    MsgBox "Saved Succesfully "
    Form_Load
End Sub

Private Sub Form_Load()
    gBranch = "HO"
    'Me.Height = 8625
    'Me.Width = 11535
    txtDateFrom.Value = Now
    txtDateTo.Value = Now
    lblLink.Caption = "Link"
    txtF154.text = ""
    'Call comboboxaddfromdata(CmbParty, "Select Name From Master Where Flag ='L' and basegr in ('S','U') Order By Name", "Name")
    'F001
    'F002
    'F003
    'F004
    'F005
    'F006
    'F007
    'F008
    'F009
    'F124
    'F125
    'F126
    'F127
    'F130
    'F138
    'F139
    'F140
    'F141
    'F142
    'F143
    'F144
    Dim mRs As New ADODB.Recordset
    Dim mStr
    mStr = "Select Distinct Head,Fld from Addons Where Branch = 'HO' And Subtype = 'IC' And Fld in ('F001','F002','F003','F004','F005','F006'," _
            & "'F007','F008','F009','F124','F125','F126','F127','F130','F138','F139','F140','F141','F142','F143','F144','F154') Order BY Fld"
    mRs.Open mStr, CnnDatabase, adOpenDynamic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            If UCase(mRs!Fld) = "F001" Then
                lblF001.Caption = mRs!Head
            ElseIf UCase(mRs!Fld) = "F002" Then
                lblf002.Caption = mRs!Head
            ElseIf UCase(mRs!Fld) = "F003" Then
                lblf003.Caption = mRs!Head
            ElseIf UCase(mRs!Fld) = "F004" Then
                lblf004.Caption = mRs!Head
            ElseIf UCase(mRs!Fld) = "F005" Then
                lblf005.Caption = mRs!Head
            ElseIf UCase(mRs!Fld) = "F006" Then
                lblf006.Caption = mRs!Head
            ElseIf UCase(mRs!Fld) = "F007" Then
                lblf007.Caption = mRs!Head
            ElseIf UCase(mRs!Fld) = "F008" Then
                lblf008.Caption = mRs!Head
            ElseIf UCase(mRs!Fld) = "F009" Then
                lblf009.Caption = mRs!Head
            ElseIf UCase(mRs!Fld) = "F124" Then
                lblF124.Caption = mRs!Head
            ElseIf UCase(mRs!Fld) = "F125" Then
                lblf125.Caption = mRs!Head
            ElseIf UCase(mRs!Fld) = "F126" Then
                lblf126.Caption = mRs!Head
            ElseIf UCase(mRs!Fld) = "F127" Then
                lblf127.Caption = mRs!Head
            ElseIf UCase(mRs!Fld) = "F130" Then
                lblf130.Caption = mRs!Head
            ElseIf UCase(mRs!Fld) = "F138" Then
                lblf138.Caption = mRs!Head
            ElseIf UCase(mRs!Fld) = "F139" Then
                lblf139.Caption = mRs!Head
            ElseIf UCase(mRs!Fld) = "F140" Then
                lblf140.Caption = mRs!Head
            ElseIf UCase(mRs!Fld) = "F141" Then
                lblf141.Caption = mRs!Head
            ElseIf UCase(mRs!Fld) = "F142" Then
                lblf142.Caption = mRs!Head
            ElseIf UCase(mRs!Fld) = "F143" Then
                lblf143.Caption = mRs!Head
            ElseIf UCase(mRs!Fld) = "F144" Then
                lblf144.Caption = mRs!Head
            ElseIf UCase(mRs!Fld) = "F154" Then
                lblf154.Caption = mRs!Head
            End If
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    txtF001.text = ""
    txtF002.text = ""
    txtF003.text = ""
    txtF004.text = ""
    txtF005.text = ""
    txtF006.text = ""
    txtF007.text = ""
    txtF008.text = ""
    txtF009.text = ""
    txtF124.text = ""
    txtF125.text = ""
    txtF126.text = ""
    txtF127.text = ""
    txtF130.text = ""
    txtF138.text = ""
    txtF139.text = ""
    txtF140.text = ""
    txtF141.text = ""
    txtF142.text = ""
    txtF143.text = ""
    txtF144.text = ""
    txtF154.text = ""
End Sub
 
Private Sub txtF154_LostFocus()
 If txtF154.text <> "" Or txtF154.text <> " " Then txtF154.text = Format(txtF154.text, "DD/MM/YYYY")
End Sub
