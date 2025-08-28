VERSION 5.00
Object = "{4AF2E72A-DCAC-11D4-8416-002018C0154A}#2.1#0"; "newdatec.ocx"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmFaceUpdate 
   Caption         =   "Update Inout Details From FaceLogs"
   ClientHeight    =   8325
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   12795
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   8325
   ScaleWidth      =   12795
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
      StartDate       =   41498
      LastDate        =   41498
      Text            =   "29/03/0303"
   End
   Begin XButtons.XButton cmdUpdate 
      Height          =   510
      Left            =   4080
      TabIndex        =   2
      Top             =   240
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   900
      ForeColor       =   0
      Caption         =   "&GetData"
      Picture         =   "FrmFaceUpdate.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   134014
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Attendance Date :"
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
      Width           =   1500
   End
End
Attribute VB_Name = "FrmFaceUpdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdUpdate_Click()
    Dim mRs As New ADODB.Recordset
    Dim mDate As String
    mDate = Format(txtDate.Text, "DD-MMM-YYYY")
    mRs.Open "Select * From Facelogs Where Cast(Time as Date) = '" + mDate + "' Order by EnrollId", Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
    Dim mEmpid As String, mTime As String, mFlag As String
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Dim mShift As String
            mShift = CStr(FindValue("Select shift From Employee Where EmpCompId ='" + mRs!Enrollid + "'"))
            mShift = FindValue("Select isnull(Name,'') from Shift Where Code='" + mShift + "'")
            If mEmpid <> "" And mEmpid = mRs!Enrollid Then
                mTime = FindValue("Select convert(char(5),Cast('" + mRs!Time + "' as Datetime),108)")
                If mShift = "1st" Then
                    If mTime > "08:15" And mTime <= "13:00" Then
                        mFlag = "Leave"
                    ElseIf mTime > "13:00" And mTime <= "16:59" Then
                        mFlag = "HalfDay"
                    ElseIf mTime >= "17:00" Then
                        mFlag = ""
                    End If
                ElseIf mShift = "2nd" Then
                    If mTime > "08:15" And mTime <= "13:00" Then
                        mFlag = "Leave"
                    ElseIf mTime > "13:00" And mTime <= "16:59" Then
                        mFlag = "HalfDay"
                    ElseIf mTime >= "17:00" Then
                        mFlag = ""
                    End If
                
                ElseIf mShift = "3rd" Then
                    If mTime > "08:15" And mTime <= "13:00" Then
                        mFlag = "Leave"
                    ElseIf mTime > "13:00" And mTime <= "16:59" Then
                        mFlag = "HalfDay"
                    ElseIf mTime >= "17:00" Then
                        mFlag = ""
                    End If
                ElseIf mShift = "General 2nd" Then
                    If mTime > "08:15" And mTime <= "13:00" Then
                        mFlag = "Leave"
                    ElseIf mTime > "13:00" And mTime <= "16:59" Then
                        mFlag = "HalfDay"
                    ElseIf mTime >= "17:00" Then
                        mFlag = ""
                    End If
                ElseIf mShift = "General 2nd" Then
                    If mTime > "08:15" And mTime <= "13:00" Then
                        mFlag = "Leave"
                    ElseIf mTime > "13:00" And mTime <= "16:59" Then
                        mFlag = "HalfDay"
                    ElseIf mTime >= "17:00" Then
                        mFlag = ""
                    End If
                End If
            Else
                If mShift = "1st" Then
                    If mTime > "08:15" And mTime <= "13:00" Then
                        mFlag = "Leave"
                    ElseIf mTime > "13:00" And mTime <= "16:59" Then
                        mFlag = "HalfDay"
                    ElseIf mTime >= "17:00" Then
                        mFlag = ""
                    End If
                ElseIf mShift = "2nd" Then
                    If mTime > "08:15" And mTime <= "13:00" Then
                        mFlag = "Leave"
                    ElseIf mTime > "13:00" And mTime <= "16:59" Then
                        mFlag = "HalfDay"
                    ElseIf mTime >= "17:00" Then
                        mFlag = ""
                    End If
                ElseIf mShift = "3rd" Then
                    If mTime > "08:15" And mTime <= "13:00" Then
                        mFlag = "Leave"
                    ElseIf mTime > "13:00" And mTime <= "16:59" Then
                        mFlag = "HalfDay"
                    ElseIf mTime >= "17:00" Then
                        mFlag = ""
                    End If
                ElseIf mShift = "General 2nd" Then
                    If mTime > "08:15" And mTime <= "13:00" Then
                        mFlag = "Leave"
                    ElseIf mTime > "13:00" And mTime <= "16:59" Then
                        mFlag = "HalfDay"
                    ElseIf mTime >= "17:00" Then
                        mFlag = ""
                    End If
                ElseIf mShift = "General 2nd" Then
                    If mTime > "08:15" And mTime <= "13:00" Then
                        mFlag = "Leave"
                    ElseIf mTime > "13:00" And mTime <= "16:59" Then
                        mFlag = "HalfDay"
                    ElseIf mTime >= "17:00" Then
                        mFlag = ""
                    End If
                End If
            End If
            
            
            
            mEmpid = mRs!Enrollid
            mRs.MoveNext
        Loop
    End If
End Sub

Private Sub Form_Load()
'Dim Cnndatabase As New ADODB.Connection
'    Dim rsmain As New ADODB.Recordset
'    Dim mserver As String, mNature001 As String, mnTfatset As String, mPassword As String, gBranch As String
'    Dim mRecordSet As New ADODB.Recordset, rsEply As New ADODB.Recordset
'    Set Cnndatabase = Nothing
'    Cnndatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
'    rsmain.CursorLocation = adUseClient
'    rsmain.Open "select * from sqlserver", Cnndatabase, adOpenKeyset, adLockPessimistic
'    If rsmain.EOF = False Then
'        mserver = rsmain.Fields("servername")
'        mNature001 = rsmain.Fields("Nature001")
'        mnTfatset = rsmain.Fields("nTfatset")
'        mPassword = IIf(IsNull(rsmain.Fields("Password")) = True, "", rsmain.Fields("Password"))
'        gBranch = rsmain.Fields("Branch")
'    End If
'
'    Cnndatabase.Close
''
'    Dim mconnstr As String
'    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;server=" + mserver + ";Initial Catalog=" + mNature001
'
'
Me.Top = 100
Me.Left = 100


End Sub
