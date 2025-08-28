VERSION 5.00
Begin VB.MDIForm FrmMain 
   BackColor       =   &H8000000C&
   Caption         =   "QC module"
   ClientHeight    =   7245
   ClientLeft      =   225
   ClientTop       =   570
   ClientWidth     =   13275
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.Menu File 
      Caption         =   "&File"
      Visible         =   0   'False
      Begin VB.Menu Exit 
         Caption         =   "&Exit"
         Shortcut        =   ^X
      End
   End
   Begin VB.Menu Transaction 
      Caption         =   "&Transaction"
      Visible         =   0   'False
      Begin VB.Menu AttendUpdate 
         Caption         =   "Pick Data From Machine"
         Shortcut        =   ^P
      End
      Begin VB.Menu mnuGatepass 
         Caption         =   "Employee Gatepass Entry"
         Shortcut        =   ^G
      End
      Begin VB.Menu MnuAttend 
         Caption         =   "Manual Attendance Entry"
         Shortcut        =   ^M
      End
      Begin VB.Menu mnuSal 
         Caption         =   "Salary Entry"
         Shortcut        =   {F5}
      End
   End
   Begin VB.Menu mnuReport 
      Caption         =   "&Reports"
      Visible         =   0   'False
   End
End
Attribute VB_Name = "FrmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub AttendUpdate_Click()
    FrmPickTime.Show
End Sub

Private Sub Exit_Click()
    Unload Me
End Sub

Private Sub MnuAttend_Click()
    frmAttendanceEntry.Show
End Sub

Private Sub mnuGatepass_Click()
    FrmGatePass.Show
End Sub

Private Sub mnuSal_Click()
    If Dir(App.Path + "\" + "Salary Entry.exe") = "" Then
        MsgBox App.Path + "\" + "Salary Entry.exe" + " exe not found", vbOKOnly + vbInformation
        Exit Sub
    End If
    Shell App.Path + "\" + "Salary Entry.exe", vbHide
End Sub
