VERSION 5.00
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmTimeValidate 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   3960
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   4395
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3960
   ScaleWidth      =   4395
   StartUpPosition =   2  'CenterScreen
   Begin SSLProd.datecontrol txtDateFrom 
      Height          =   315
      Left            =   2400
      TabIndex        =   6
      Top             =   240
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   556
   End
   Begin MSComCtl2.DTPicker txtStartTime 
      Height          =   375
      Left            =   2400
      TabIndex        =   4
      Top             =   840
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      Format          =   87162882
      CurrentDate     =   40406
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   3045
      TabIndex        =   2
      Top             =   3240
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Discard"
      Picture         =   "FrmTimeValidate.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   854910
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   1920
      TabIndex        =   3
      Top             =   3240
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Accept"
      Picture         =   "FrmTimeValidate.frx":055A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   854910
   End
   Begin MSComCtl2.DTPicker txtEndTime 
      Height          =   375
      Left            =   2400
      TabIndex        =   5
      Top             =   2040
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      Format          =   87162882
      CurrentDate     =   40406
   End
   Begin SSLProd.datecontrol txtDateTo 
      Height          =   315
      Left            =   2400
      TabIndex        =   8
      Top             =   1560
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   556
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Production End   Date"
      Height          =   375
      Left            =   120
      TabIndex        =   9
      Top             =   1560
      Width           =   2295
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Production Start Date"
      Height          =   375
      Left            =   120
      TabIndex        =   7
      Top             =   240
      Width           =   2295
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   4920
      Y1              =   3000
      Y2              =   3000
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "End Time"
      Height          =   375
      Left            =   960
      TabIndex        =   1
      Top             =   2040
      Width           =   1455
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Start Time"
      Height          =   375
      Left            =   960
      TabIndex        =   0
      Top             =   840
      Width           =   1455
   End
End
Attribute VB_Name = "FrmTimeValidate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    'Production date --> Start Date <Stock.MfgDate> and End Date <Stock.ordDate>
    'Time from  & to save  in Stock.BillNumber as '23:50-01:37'
    '
    
Private Sub cmdCancel_Click()
    Me.Tag = ""
    Me.Hide
End Sub

Private Sub cmdSave_Click()
    Dim m As String
    Dim m1 As String
    
    If DateValue(txtDateFrom.mDocDate) > DateValue(frmmfg.DateDoc.mDocDate) Then
        MsgBox gSal + " Production Start Date not allowed greater than document date", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If DateValue(txtDateTo.mDocDate) < DateValue(txtDateFrom.mDocDate) Then
        MsgBox gSal + " Production End Date not allowed less than document date", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    m1 = TimeValue(txtStartTime.Value)
    
    If TimeValue(txtStartTime.Value) >= Format(txtEndTime.Value, "hh:mm:ss") Then
        MsgBox "End time should greater then start time", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If Dir(App.Path + "\TfatTimeValidation.Inf") <> "" Then
        'Compare last end time of this machine with entered start time.
        Dim mStr As String
        mStr = "Select Top 1 IsNull(Type+' '+Srl,'') as Srl " _
            & " From Stock " _
            & " where Machine='" + frmmfg.cmbMachine.text + "' And SubType='MP'" _
            & " And MfgDate>='" + MMddYY(txtDateFrom.mDocDate) + " " + Format(txtStartTime.Value, "hh:mm:ss") + "'" _
            & " And ordDate<='" + MMddYY(txtDateTo.mDocDate) + " " + Format(txtEndTime.Value, "hh:mm:ss") + "'"
        mStr = FindValue(mStr)
        
        If mStr <> "" Then
            MsgBox gSal + " Job no." + mStr + " processed during this time on machine. Can't Accept", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
    
    If DateValue(MMddYY(txtDateTo.mDocDate)) = DateValue(MMddYY(txtDateFrom.mDocDate)) Then
        If TimeValue(Format(txtStartTime.Value, "hh:mm:ss")) > TimeValue(Format(txtEndTime.Value, "hh:mm:ss")) Then
            MsgBox gSal + "Start time greater than end time is not allow. Can't Accept", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
    
    Me.Tag = Format(txtStartTime.Value, "hh:mm:ss") + "-" + Format(txtEndTime.Value, "hh:mm:ss")
    Me.Hide
End Sub

Private Sub Form_Load()
    If gSubtype = "FS" Or gSubtype = "IS" Then
        txtDateFrom.getdate FrmSubCont.DateDoc.mDocDate
        txtDateTo.getdate FrmSubCont.DateDoc.mDocDate
    Else
        txtDateFrom.getdate frmmfg.DateDoc.mDocDate
        txtDateTo.getdate frmmfg.DateDoc.mDocDate
    End If
    txtDateTo.periodcheck = ""
    txtDateFrom.periodcheck = ""
    'Added BY Ritesh on 18-Jun-2011 for lock Start time
    txtStartTime.Enabled = False
    txtDateFrom.lockdate
End Sub

Private Sub cmdsave123_Click()
    If DateValue(txtDateFrom.mDocDate) > DateValue(frmmfg.DateDoc.mDocDate) Then
        MsgBox gSal + " Production Start Date not allowed greater than document date", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If DateValue(txtDateTo.mDocDate) < DateValue(txtDateFrom.mDocDate) Then
        MsgBox gSal + " Production End Date not allowed less than document date", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    'Compare last end time of this machine with entered start time.
    Dim mStr As String
    mStr = "Select Top 1 IsNull(Type+' '+Srl,'') as Srl " _
        & " From Stock " _
        & " where Machine='" + frmmfg.cmbMachine.text + "'" _
        & " And MfgDate='" + MMddYY(txtDateFrom.mDocDate) + "'" _
        & " And ordDate='" + MMddYY(txtDateTo.mDocDate) + "'" _
        & " And Ltrim(Rtrim(BillNumber))<>'' " _
        & " And ((Cast(SubString(BillNumber,1,2)+SubString(BillNumber,4,2) as int) Between " + Format(txtStartTime.Value, "hhmm") + "  And " + Format(txtEndTime.Value, "hhmm") + " ) " _
        & " or (Cast(SubString(BillNumber,7,2)+SubString(BillNumber,10,2) as int) Between " + Format(txtStartTime.Value, "hhmm") + " And " + Format(txtEndTime.Value, "hhmm") + " ))"
    mStr = FindValue(mStr)
    
    If mStr <> "" Then
        MsgBox gSal + " Job no." + mStr + " processed during this time on machine. Can't Accept", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If TimeValue(Format(txtStartTime.Value, "hh:mm:ss")) > TimeValue(Format(txtEndTime.Value, "hh:mm:ss")) Then
        MsgBox gSal + "Start time greater than end time is not allow. Can't Accept", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    Me.Tag = Format(txtStartTime.Value, "hh:mm:ss") + "-" + Format(txtEndTime.Value, "hh:mm:ss")
    Me.Hide
End Sub


