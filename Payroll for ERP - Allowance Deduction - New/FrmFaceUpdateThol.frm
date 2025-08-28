VERSION 5.00
Object = "{4AF2E72A-DCAC-11D4-8416-002018C0154A}#2.1#0"; "NewDateC.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmFaceUpdateThol 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "Update Inout Details From FaceLogs"
   ClientHeight    =   1305
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   5775
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   1305
   ScaleWidth      =   5775
   Begin NewDateC.NewDate txtDate 
      Height          =   330
      Left            =   2040
      TabIndex        =   0
      Top             =   240
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   582
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      StartDate       =   45778
      LastDate        =   41498
      Text            =   "29/03/03"
   End
   Begin XButtons.XButton cmdUpdate 
      Height          =   510
      Left            =   4080
      TabIndex        =   3
      Top             =   240
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   900
      ForeColor       =   0
      Caption         =   "&Update"
      Picture         =   "FrmFaceUpdateThol.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   199674
   End
   Begin NewDateC.NewDate txtDateTo 
      Height          =   330
      Left            =   2040
      TabIndex        =   2
      Top             =   720
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   582
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      StartDate       =   41498
      LastDate        =   41498
      Text            =   "29/03/03"
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "To Date"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Index           =   0
      Left            =   240
      TabIndex        =   4
      Top             =   720
      Width           =   645
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Fron Date"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Index           =   17
      Left            =   240
      TabIndex        =   1
      Top             =   285
      Width           =   810
   End
End
Attribute VB_Name = "FrmFaceUpdateThol"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdUpdate_Click()
Dim Rs As ADODB.Recordset
Dim cmd As ADODB.Command
Dim conn As ADODB.Connection
Dim sql As String

Dim FromDate As String
Dim ToDate As String

FromDate = txtDate.Text
ToDate = txtDateTo.Text

Dim Cnndatabase As New ADODB.Connection
    Dim rsmain As New ADODB.Recordset
    Dim mserver As String, mNature001 As String, mnTfatset As String, mPassword As String, gBranch As String
    Dim mRecordSet As New ADODB.Recordset, rsEply As New ADODB.Recordset
    Set Cnndatabase = Nothing
    Cnndatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", Cnndatabase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        mserver = rsmain.Fields("servername")
        mNature001 = rsmain.Fields("Nature001")
        mnTfatset = rsmain.Fields("nTfatset")
        'mPassword = IIf(IsNull(rsmain.Fields("Password")) = True, "", rsmain.Fields("Password"))
        gBranch = rsmain.Fields("Branch")
    End If

    Cnndatabase.Close


On Error GoTo InsertError


Set conn = New ADODB.Connection
conn.Open "Provider=SQLOLEDB;Data Source='" + mserver + "';Initial Catalog='" + mNature001 + "';User ID=SA;Password="

Set cmd = New ADODB.Command
With cmd
    .ActiveConnection = conn
    .CommandType = adCmdStoredProc
    .CommandText = "Sp_GenerateFaceAttendanceThol"
'    .Parameters.Append .CreateParameter("@FromDate", adDate, adParamInput, , Format(FromDate, "yyyy-mm-dd"))
 '   .Parameters.Append .CreateParameter("@ToDate", adDate, adParamInput, , Format(ToDate, "yyyy-mm-dd"))
 .Parameters.Append .CreateParameter("@FromDate", adDate, adParamInput, , CDate(FromDate))
.Parameters.Append .CreateParameter("@ToDate", adDate, adParamInput, , CDate(ToDate))

End With

Set Rs = New ADODB.Recordset
Rs.Open cmd, , adOpenStatic, adLockReadOnly

Do While Not Rs.EOF
    Dim ADate As Date
    Dim Empid As String
    Dim InTime As Variant
    Dim OutTime As Variant
    Dim InTime1 As Variant
    Dim InTime2 As Variant
    Dim InTime3 As Variant
    Dim InTime4 As Variant
    Dim OutTime1 As Variant
    Dim OutTime2 As Variant
    Dim OutTime3 As Variant
    Dim OutTime4 As Variant
    Dim TouchValue As String
    Dim HwSerial As String
    Dim HwSerial2 As String
    Dim Authids As String

    ADate = Rs("PunchDate")
    Empid = Rs("EmpId")
    InTime = Rs("InTime")
    OutTime = Rs("OutTime")
    InTime1 = Rs("OtherTime1")
    InTime2 = Rs("OtherTime2")
    InTime3 = Rs("OtherTime3")
    InTime4 = Rs("OtherTime4")
    OutTime1 = Rs("OtherTime5")
    OutTime2 = Null
    OutTime3 = Null
    OutTime4 = Null
    HwSerial = ""
    HwSerial2 = ""
    Authids = ""

    TouchValue = Format(ADate, "yyyymmdd") & Format(Time, "hhmm")
    

Dim mRate As String
'mRate = CStr(FindValue("Select Employee.RateHour From employee Where Empid = '" + Empid + "'"))

    ' Check if record exists
   Dim cmdCheck As ADODB.Command
Dim rsCheck As ADODB.Recordset

Set cmdCheck = New ADODB.Command
With cmdCheck
    .ActiveConnection = conn
    .CommandText = "SELECT * FROM InOutDetails WHERE ADate = ? AND Empid = ?"
    .CommandType = adCmdText
    .Parameters.Append .CreateParameter(, adDate, adParamInput, , CDate(ADate))
    .Parameters.Append .CreateParameter(, adVarChar, adParamInput, 50, Empid)
End With

Set rsCheck = New ADODB.Recordset
rsCheck.Open cmdCheck, , adOpenKeyset, adLockOptimistic

    If Not rsCheck.EOF Then
        Dim needsUpdate As Boolean
        needsUpdate = False
        
        ' Update only if needed
        If IsNull(rsCheck("InTime")) And Not IsNull(InTime) Then
            rsCheck("InTime") = InTime
            needsUpdate = True
        End If

        If IsNull(rsCheck("OutTime")) And Not IsNull(OutTime) Then
            rsCheck("OutTime") = OutTime
            needsUpdate = True
        End If

        If needsUpdate Then
            rsCheck.Update
        End If
    Else
        ' Insert if not exists
        sql = "INSERT INTO InOutDetails (ADate, Empid, InTime, InTime1, InTime2, InTime3, InTime4, " & _
              "OutTime, OutTime1, OutTime2, OutTime3, OutTime4, Updated, Locked, HwSerial, HWserial2, " & _
              "Authids, EnteredBy, Updatein, UpdateOut, TouchValue,  AUTHORISE) " & _
              "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, 0, ?, ?, ?, 'AUTOTHOL', 0, 0, ?,  0)"

        Dim insertCmd As ADODB.Command
        Set insertCmd = New ADODB.Command
        With insertCmd
            .ActiveConnection = conn
            .CommandText = sql
            .CommandType = adCmdText
            .Parameters.Append .CreateParameter(, adDate, , , CDate(ADate))
            .Parameters.Append .CreateParameter(, adVarChar, , 50, Empid)
            .Parameters.Append .CreateParameter(, adDBTimeStamp, , , IIf(IsNull(InTime), Null, InTime))
            .Parameters.Append .CreateParameter(, adDBTimeStamp, , , IIf(IsNull(InTime1), Null, InTime1))
            .Parameters.Append .CreateParameter(, adDBTimeStamp, , , IIf(IsNull(InTime2), Null, InTime2))
            .Parameters.Append .CreateParameter(, adDBTimeStamp, , , IIf(IsNull(InTime3), Null, InTime3))
            .Parameters.Append .CreateParameter(, adDBTimeStamp, , , IIf(IsNull(InTime), Null, InTime4))
            .Parameters.Append .CreateParameter(, adDBTimeStamp, , , IIf(IsNull(OutTime), Null, OutTime))
            .Parameters.Append .CreateParameter(, adDBTimeStamp, , , IIf(IsNull(OutTime1), Null, OutTime1))
            .Parameters.Append .CreateParameter(, adDBTimeStamp, , , IIf(IsNull(OutTime2), Null, OutTime2))
            .Parameters.Append .CreateParameter(, adDBTimeStamp, , , IIf(IsNull(OutTime3), Null, OutTime3))
            .Parameters.Append .CreateParameter(, adDBTimeStamp, , , IIf(IsNull(OutTime4), Null, OutTime4))
            .Parameters.Append .CreateParameter(, adVarChar, , 50, HwSerial)
            .Parameters.Append .CreateParameter(, adVarChar, , 50, HwSerial2)
            .Parameters.Append .CreateParameter(, adVarChar, , 100, Authids)
            .Parameters.Append .CreateParameter(, adVarChar, , 20, TouchValue)
            
            .Execute
        End With
    End If

    rsCheck.Close
    Set rsCheck = Nothing

    Rs.MoveNext
Loop

MsgBox "Records processed successfully!", vbInformation

Rs.Close
Set Rs = Nothing
conn.Close
Set conn = Nothing


InsertError:
If Err.Number <> 0 Then MsgBox "Insert failed: " & Err.Description
End Sub

Private Sub Form_Load()
txtDate.Text = Now
txtDateTo.Text = Now
''
'    Dim mconnstr As String
'    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;server=" + mserver + ";Initial Catalog=" + mNature001
'
'
Me.Top = 100
Me.Left = 100
Me.Width = 6015
Me.Height = 1890
End Sub
