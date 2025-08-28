VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmGRNAddonNew 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   3915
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
   ScaleHeight     =   3915
   ScaleWidth      =   12690
   Begin VB.ComboBox txtF146 
      Height          =   330
      Left            =   1560
      TabIndex        =   16
      Top             =   2280
      Width           =   5655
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
         TabIndex        =   15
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
         TabIndex        =   14
         Top             =   840
         Value           =   -1  'True
         Width           =   1815
      End
      Begin MSComCtl2.DTPicker txtDateFrom 
         Height          =   375
         Left            =   840
         TabIndex        =   9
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
         Format          =   118751233
         CurrentDate     =   40985
      End
      Begin MSComCtl2.DTPicker txtDateTo 
         Height          =   375
         Left            =   2760
         TabIndex        =   10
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
         Format          =   118751233
         CurrentDate     =   40985
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "From"
         Height          =   615
         Left            =   240
         TabIndex        =   12
         Top             =   360
         Width           =   615
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "To"
         Height          =   255
         Left            =   2400
         TabIndex        =   11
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
      Left            =   11445
      TabIndex        =   2
      Top             =   3360
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmGRNAddonNew.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1442998
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   10320
      TabIndex        =   3
      Top             =   3360
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmGRNAddonNew.frx":055A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1442998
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
      Picture         =   "FrmGRNAddonNew.frx":0AB4
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1442998
   End
   Begin VB.Label lblLink 
      BackStyle       =   0  'Transparent
      Caption         =   "Link"
      Height          =   375
      Left            =   8880
      TabIndex        =   13
      Top             =   1320
      Width           =   735
   End
   Begin VB.Label lblf146 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "F146"
      Height          =   210
      Left            =   240
      TabIndex        =   8
      Top             =   2280
      Width           =   405
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Addon 1"
      Height          =   210
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   705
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
      Top             =   3240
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
Attribute VB_Name = "FrmGRNAddonNew"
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
                            txtF146.text = rspick!F146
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
       mStr = "Update AddonIC Set F146 = '" + txtF146.text + "' " _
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
    Dim mStr As String
    mStr = "Select Distinct Head,Fld,Convert(Varchar(1000),QueryText) as QueryText from Addons Where Branch = 'HO' And Subtype = 'IC' And Fld in ('F146') Order BY Fld"
    mRs.Open mStr, CnnDatabase, adOpenDynamic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            If UCase(mRs!Fld) = "F146" Then
                lblf146.Caption = mRs!Head
                'Dim mStr As String
                mStr = mRs!Querytext
                comboboxaddfromdata txtF146, mStr, ""
                If txtF146.ListCount > 0 Then
                    txtF146.ListIndex = 0
                End If
            End If
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    txtF146.text = ""
End Sub
