VERSION 5.00
Begin VB.MDIForm FrmMain 
   Appearance      =   0  'Flat
   BackColor       =   &H00DBE0CB&
   Caption         =   "PAYROLL"
   ClientHeight    =   3030
   ClientLeft      =   225
   ClientTop       =   870
   ClientWidth     =   4560
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.Menu File 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu Exit 
         Caption         =   "&Exit"
      End
   End
   Begin VB.Menu Transaction 
      Caption         =   "&Transactions"
      Begin VB.Menu mnuStockValue 
         Caption         =   "&Stock Valuation"
      End
      Begin VB.Menu mnuBrokrage 
         Caption         =   "Brokrage Report"
      End
      Begin VB.Menu mnuSpnl 
         Caption         =   "Scriptwise P and L"
      End
      Begin VB.Menu mnuint 
         Caption         =   "Intrest Calculation"
      End
      Begin VB.Menu mnupnl 
         Caption         =   "P and L report"
      End
   End
End
Attribute VB_Name = "FrmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub AttendanceUpdate_Click()
    FrmAttenUpdate.Show
End Sub

Private Sub Exit_Click()
    Unload frmAttendanceERROR
    Unload FrmAttendanceNew
    Unload FrmAttenUpdate
    Unload Me
End Sub

Private Sub HD_Click()
    FrmPaidHoliday.Show
End Sub

Private Sub HoursUpdate_Click()
    FrmAttendanceNew.Show
End Sub

Private Sub ManualAttendanceEntry_Click()
    frmAttendanceEntry.Show
End Sub


Private Sub MDIForm_Load()
    If UCase(FrmPassWord.gUser) <> "SUPER" Then
        'GetUserData
    End If
End Sub

Private Sub mnuDelete_Click()
    FrmDeleteAttend.Show
End Sub

Private Sub MnuLeaveApplication_Click()
    FrmLeave.Show
End Sub

Private Sub MnuSection_Click()
    FrmCrewUpdateNEW.Show
End Sub

Private Sub MnuShiftUpdate_Click()
    FrmShiftUpdate.Show
End Sub

Private Sub req_Click()
    FrmRequisation.Show
End Sub

Private Sub SalaryUpdate_Click()
    FrmSalaryUpdate.Show
End Sub

Private Sub ShiftRotation_Click()
    FrmShiftRotation.Show
End Sub

Private Sub UpdateMachine_Click()
    FrmMachineUpdate.Show
End Sub
'Private Function GetUserData()
'    Dim AccessDatabase As New ADODB.Connection, rsmain As New ADODB.Recordset
'    AccessDatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
'    rsmain.CursorLocation = adUseClient
'    rsmain.Open "select * from UserRights Where Ids = '" + FrmPassWord.gUser + "'", AccessDatabase, adOpenKeyset, adLockPessimistic
'    If rsmain.EOF = False Then
'        Do While rsmain.EOF <> True
'            If rsmain!Descr = "Leave Application" Then
'                If rsmain!Access = True Then
'                    FrmMain.MnuLeaveApplication.Visible = True
'                Else
'                    FrmMain.MnuLeaveApplication.Visible = False
'                End If
'            ElseIf rsmain!Descr = "Attendance Update" Then
'                If rsmain!Access = True Then
'                   FrmMain.AttendanceUpdate.Visible = True
'                Else
'                    FrmMain.AttendanceUpdate.Visible = False
'                End If
'            ElseIf rsmain!Descr = "Delete Attendance Entry" Then
'                If rsmain!Access = True Then
'                    FrmMain.mnuDelete.Visible = True
'                Else
'                    FrmMain.mnuDelete.Visible = False
'                End If
'            ElseIf rsmain!Descr = "ManualAttendance Entry" Then
'                If rsmain!Access = True Then
'                    FrmMain.ManualAttendanceEntry.Visible = True
'                Else
'                    FrmMain.ManualAttendanceEntry.Visible = False
'                End If
'            ElseIf rsmain!Descr = "Hours Update" Then
'                If rsmain!Access = True Then
'                    FrmMain.HoursUpdate.Visible = True
'                Else
'                    FrmMain.HoursUpdate.Visible = False
'                End If
'            ElseIf rsmain!Descr = "Salary Update" Then
'                If rsmain!Access = True Then
'                    FrmMain.SalaryUpdate.Visible = True
'                Else
'                    FrmMain.SalaryUpdate.Visible = False
'                End If
'            ElseIf rsmain!Descr = "Sectionwise Worker Entry" Then
'                If rsmain!Access = True Then
'                    FrmMain.MnuSection.Visible = True
'                Else
'                    FrmMain.MnuSection.Visible = False
'                End If
'            ElseIf rsmain!Descr = "Updates From Machine" Then
'                If rsmain!Access = True Then
'                    FrmMain.UpdateMachine.Visible = True
'                Else
'                    FrmMain.UpdateMachine.Visible = False
'                End If
'            ElseIf rsmain!Descr = "Manual Shift Update" Then
'                If rsmain!Access = True Then
'                    FrmMain.MnuShiftUpdate.Visible = True
'                Else
'                    FrmMain.MnuShiftUpdate.Visible = False
'                End If
'            ElseIf rsmain!Descr = "Paid Holiday" Then
'                If rsmain!Access = True Then
'                    FrmMain.HD.Visible = True
'                Else
'                    FrmMain.HD.Visible = False
'                End If
'            ElseIf rsmain!Descr = "Requisation Entry" Then
'                If rsmain!Access = True Then
'                    FrmMain.mnuReqEntry.Visible = True
'                Else
'                    FrmMain.mnuReqEntry.Enabled = False
'                End If
'            End If
'            rsmain.MoveNext
'        Loop
'    End If
'
'    AccessDatabase.Close
'
'End Function

Private Sub mnuBrokrage_Click()
    Dim bolShell As Boolean
    bolShell = Shell(App.Path & "\Brokrage Report.exe", Maximum)
End Sub

Private Sub mnuint_Click()
    Dim bolShell As Boolean
    bolShell = Shell(App.Path & "\Intrest Calculation.exe", Maximum)
End Sub

Private Sub mnupnl_Click()
     Dim bolShell As Boolean
    bolShell = Shell(App.Path & "\P and L.exe", Maximum)
End Sub

Private Sub mnuSpnl_Click()
    Dim bolShell As Boolean
    bolShell = Shell(App.Path & "\Scriptwise P and L.exe", Maximum)
End Sub

Private Sub mnuStockValue_Click()
    Dim bolShell As Boolean
    bolShell = Shell(App.Path & "\Stock Valuation TFat.exe", Maximum)
End Sub
