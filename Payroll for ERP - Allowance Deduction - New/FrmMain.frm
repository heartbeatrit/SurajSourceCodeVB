VERSION 5.00
Begin VB.MDIForm FrmMain 
   Appearance      =   0  'Flat
   BackColor       =   &H0000C0C0&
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
   Begin VB.Menu mnuMaster 
      Caption         =   "Master"
      Begin VB.Menu mnuEmpMaster 
         Caption         =   "Employee Master"
      End
      Begin VB.Menu MnuReqentry 
         Caption         =   "Requirement Entry"
         Visible         =   0   'False
      End
   End
   Begin VB.Menu Transaction 
      Caption         =   "&Transactions"
      Begin VB.Menu AttendanceUpdate 
         Caption         =   "&Attendance Update"
         Shortcut        =   ^A
      End
      Begin VB.Menu mnuDelete 
         Caption         =   "&Delete Attendance Entry"
      End
      Begin VB.Menu ManualAttendanceEntry 
         Caption         =   "&Manual Attendance Entry"
         Shortcut        =   ^M
      End
      Begin VB.Menu HoursUpdate 
         Caption         =   "&Hours Update"
         Shortcut        =   ^H
      End
      Begin VB.Menu SalaryUpdate 
         Caption         =   "&Salary Update"
         Shortcut        =   ^U
      End
      Begin VB.Menu Mnusection 
         Caption         =   "&Section wise Worker Entry"
      End
      Begin VB.Menu mnushiftupdate 
         Caption         =   "Shift Update "
      End
      Begin VB.Menu Update 
         Caption         =   "Update From Machine"
      End
      Begin VB.Menu mnuLeave 
         Caption         =   "&Leave Application"
      End
      Begin VB.Menu mnuface 
         Caption         =   "Face data Update in Inout"
      End
      Begin VB.Menu mnufacethol 
         Caption         =   "Face data Update in Inout-Thol"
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
Private Sub DelAtten_Click()
    FrmDeleteAttend.Show
End Sub
Private Sub Exit_Click()
    Unload frmAttendanceERROR
    Unload FrmAttendanceNew
    Unload FrmAttenUpdate
    Unload Me
End Sub
Private Sub HoursUpdate_Click()
    FrmAttendanceNew.Show
End Sub
Private Sub ManualAttendanceEntry_Click()
    frmAttendanceEntry.Show
End Sub

Private Sub MDIForm_Load()
    If UCase(FrmPassWord.gUser) <> "SUPER" Then
        GetUserData
    End If
End Sub

Private Sub mnuEmpMaster_Click()
    FrmEmployee.Show
End Sub

Private Sub MnuFace_Click()
    FrmFaceUpdate.Show
End Sub

Private Sub mnufacethol_Click()
    FrmFaceUpdateThol.Show
End Sub

Private Sub mnuLeave_Click()
    FrmLeave.Show
End Sub

Private Sub MnuReqentry_Click()
    FrmRequisation.Show
End Sub

Private Sub Mnusection_Click()
    FrmCrewUpdateNEW.Show
End Sub

Private Sub MUpdate_Click()
    FrmMachineUpdate.Show
End Sub

Private Sub mnushiftupdate_Click()
    FrmShiftUpdate.Show
End Sub

Private Sub SalaryUpdate_Click()
    FrmSalaryUpdate.Show
End Sub

Private Sub Shift_Click()
    FrmShiftUpdate.Show
End Sub
Private Function GetUserData()
    Dim AccessDatabase As New ADODB.Connection, rsmain As New ADODB.Recordset
    AccessDatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from UserRights Where Ids = '" + FrmPassWord.gUser + "'", AccessDatabase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        Do While rsmain.EOF <> True
            If rsmain!Descr = "Leave Application" Then
                If rsmain!Access = True Then
                    FrmMain.mnuLeave.Visible = True
                Else
                    FrmMain.mnuLeave.Visible = False
                End If
            ElseIf rsmain!Descr = "Attendance Update" Then
                If rsmain!Access = True Then
                   FrmMain.AttendanceUpdate.Visible = True
                Else
                    FrmMain.AttendanceUpdate.Visible = False
                End If
            ElseIf rsmain!Descr = "Delete Attendance Entry" Then
                If rsmain!Access = True Then
                    FrmMain.mnuDelete.Visible = True
                Else
                    FrmMain.mnuDelete.Visible = False
                End If
            ElseIf rsmain!Descr = "ManualAttendance Entry" Then
                If rsmain!Access = True Then
                    FrmMain.ManualAttendanceEntry.Visible = True
                Else
                    FrmMain.ManualAttendanceEntry.Visible = False
                End If
            ElseIf rsmain!Descr = "Hours Update" Then
                If rsmain!Access = True Then
                    FrmMain.HoursUpdate.Visible = True
                Else
                    FrmMain.HoursUpdate.Visible = False
                End If
            ElseIf rsmain!Descr = "Salary Update" Then
                If rsmain!Access = True Then
                    FrmMain.SalaryUpdate.Visible = True
                Else
                    FrmMain.SalaryUpdate.Visible = False
                End If
            ElseIf rsmain!Descr = "Sectionwise Worker Entry" Then
                If rsmain!Access = True Then
                    FrmMain.Mnusection.Visible = True
                Else
                    FrmMain.Mnusection.Visible = False
                End If
            ElseIf rsmain!Descr = "Updates From Machine" Then
                If rsmain!Access = True Then
                    FrmMain.Update.Visible = True
                Else
                    FrmMain.Update.Visible = False
                End If
            ElseIf rsmain!Descr = "Manual Shift Update" Then
                If rsmain!Access = True Then
                    FrmMain.mnushiftupdate.Visible = True
                Else
                    FrmMain.mnushiftupdate.Visible = False
                End If
            ElseIf rsmain!Descr = "Employee Master" Then
                If rsmain!Access = True Then
                    FrmMain.mnuEmpMaster.Visible = True
                Else
                    FrmMain.mnuEmpMaster.Visible = False
                End If
            ElseIf rsmain!Descr = "Requirement Entry" Then
                If rsmain!Access = True Then
                    FrmMain.MnuReqentry.Visible = True
                Else
                    FrmMain.MnuReqentry.Visible = False
                End If
            End If
            rsmain.MoveNext
        Loop
    End If
    
    AccessDatabase.Close
        
End Function

