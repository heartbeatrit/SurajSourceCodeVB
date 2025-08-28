VERSION 5.00
Begin VB.MDIForm FrmMain 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0FFFF&
   Caption         =   "PAYROLL"
   ClientHeight    =   3030
   ClientLeft      =   225
   ClientTop       =   870
   ClientWidth     =   4560
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu Exit 
         Caption         =   "&Exit"
      End
   End
   Begin VB.Menu mnuMaster 
      Caption         =   "&Master"
      Begin VB.Menu MnuGen 
         Caption         =   "General master"
      End
      Begin VB.Menu mnuEmpMaster 
         Caption         =   "Employee Master"
      End
   End
   Begin VB.Menu mnuTransaction 
      Caption         =   "&Transactions"
      Begin VB.Menu AttendanceUpdate 
         Caption         =   "&Attendance Update"
         Shortcut        =   ^A
      End
      Begin VB.Menu MnuAttenExcel 
         Caption         =   "&Attendance Update  From Excel"
      End
      Begin VB.Menu mnuDelete 
         Caption         =   "&Delete Attendance Entry"
         Shortcut        =   ^D
      End
      Begin VB.Menu ManualAttendanceEntry 
         Caption         =   "&Manual Attendance Entry"
         Shortcut        =   ^M
      End
      Begin VB.Menu HoursUpdate 
         Caption         =   "&Hours Update"
         Shortcut        =   ^H
      End
      Begin VB.Menu mnuFoodUpdate 
         Caption         =   "&Food Update From Excel"
         Shortcut        =   ^F
      End
      Begin VB.Menu mnuOtherDed 
         Caption         =   "&Other Deduction Update From Excel"
      End
      Begin VB.Menu SalaryUpdate 
         Caption         =   "&Salary Update"
         Shortcut        =   ^U
      End
      Begin VB.Menu ShiftRotation 
         Caption         =   "Shift Rotation"
         Shortcut        =   +{INSERT}
         Visible         =   0   'False
      End
      Begin VB.Menu MnuSection 
         Caption         =   "&Sectionwise Worker Entry"
      End
      Begin VB.Menu UpdateMachine 
         Caption         =   "&Updates From Machine"
      End
      Begin VB.Menu MnuShiftUpdate 
         Caption         =   "&Manual Shift Update"
      End
      Begin VB.Menu HD 
         Caption         =   "Paid Holiday"
      End
      Begin VB.Menu mnuExist 
         Caption         =   "Existing Req. Entry"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuReqEntry 
         Caption         =   "New Requisition Entry"
         Visible         =   0   'False
      End
      Begin VB.Menu MnuLeaveApplication 
         Caption         =   "Leave Application"
         Shortcut        =   ^L
      End
      Begin VB.Menu mnuContPay 
         Caption         =   "Contractor Payment Entry"
         Shortcut        =   ^Y
      End
      Begin VB.Menu mnucworker 
         Caption         =   "Contractor to Worker Payment Entry & Reco"
      End
      Begin VB.Menu mnuSStatus 
         Caption         =   "Salary Status Update"
         Shortcut        =   ^W
      End
      Begin VB.Menu mnuVou 
         Caption         =   "Contractor Voucher Entry"
      End
      Begin VB.Menu MnuOtEntry 
         Caption         =   "OT Entry"
         Shortcut        =   ^O
      End
      Begin VB.Menu MnuOTUpdate 
         Caption         =   "OT Update From Attendance"
      End
      Begin VB.Menu MnuRec 
         Caption         =   "Receipt Entry"
      End
      Begin VB.Menu MnuPayment 
         Caption         =   "Payment Entry"
      End
      Begin VB.Menu MnuJV 
         Caption         =   "JV Entry"
      End
      Begin VB.Menu mnuCanteen 
         Caption         =   "Canteen In Out Update From TXT"
      End
   End
   Begin VB.Menu MnuReports 
      Caption         =   "&Reports"
      Begin VB.Menu MnuLedger 
         Caption         =   "Ledger Report"
      End
      Begin VB.Menu MnuReco 
         Caption         =   "Reco"
      End
      Begin VB.Menu faceupdate 
         Caption         =   "Face data Update in Inout-CP"
      End
      Begin VB.Menu mnuthol 
         Caption         =   "Face data Update in Inout-THOL"
      End
      Begin VB.Menu mnufoodatten 
         Caption         =   "Face data Update in Inout-Food"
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

Private Sub faceupdate_Click()
FrmFaceUpdate.Show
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
        GetUserData
    End If
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Requisation'") = "" Then
        Xmain.gsDbDbf.Execute "Create Table Requisation (Post varchar(100),Plant Varchar(254),Shift varchar(10),Department varchar(254), Division varchar(254),DyDivision varchar(254),Section varchar(254),Noofworkers Int,NosofEmp Money,Required Money ,Remark Varchar(254),ReqBy Varchar(100))"
    End If
    
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Requisation' And Column_Name='Pending'") = "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE Requisation Add Pending Money"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Requisation' And Column_Name='Srl'") = "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE Requisation Add Srl varchar(100)"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Requisation' And Column_Name='Docdate'") = "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE Requisation Add Docdate Datetime"
    End If
    
'    FrmMain.mnuFile.Item(0).Visible = False
'    FrmMain.mnuTransaction.Visible = False
'    FrmDashBoard.Show
End Sub

Private Sub MnuAttenExcel_Click()
    FrmUpdateAtten.Show
End Sub

Private Sub mnuCanteen_Click()
    FrmAttenUpdateC.Show
    
End Sub

Private Sub mnuContPay_Click()
    FrmReco.Show
End Sub

Private Sub mnucworker_Click()
    FrmRecoEntry.Show
End Sub

Private Sub mnuDelete_Click()
    FrmDeleteAttend.Show
End Sub

Private Sub mnuEmpMaster_Click()
    FrmEmployeeMaster.Show
End Sub

Private Sub mnuExist_Click()
    'FrmCrewUpdateNEW.Show
End Sub

Private Sub mnufoodatten_Click()
    FrmFaceUpdateTHOLFood.Show
End Sub

Private Sub mnuFoodUpdate_Click()
    FrmFood.Show
End Sub

Private Sub MnuGen_Click()
    FrmGeneralSetup.Show
End Sub

Private Sub MnuJV_Click()
    FrmJV.Show
End Sub

Private Sub MnuLeaveApplication_Click()
    FrmLeave.Show
End Sub

Private Sub MnuLedger_Click()
    FrmLedger.Show
End Sub

Private Sub MnuOtEntry_Click()
    frmOTEntry.Show
End Sub

Private Sub mnuOtherDed_Click()
    FrmOtherDed.Show
End Sub

Private Sub MnuOTUpdate_Click()
    FrmOTUpdate.Show
End Sub

Private Sub MnuPayment_Click()
FrmPayment.Show
End Sub

Private Sub mnuRec_Click()
    FrmReceipt.Show
End Sub

Private Sub MnuReco_Click()
    FrmLedgerReco.Show
End Sub

Private Sub mnuReqEntry_Click()
    FrmRequisation.Show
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

Private Sub mnuSStatus_Click()
    FrmSalaryPost.Show
End Sub

Private Sub mnuthol_Click()
    FrmFaceUpdateTHOL.Show
End Sub

Private Sub mnuVou_Click()
    FrmVoucherEntry.Show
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
Private Function GetUserData()
    Dim AccessDatabase As New ADODB.Connection, rsmain As New ADODB.Recordset
    AccessDatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from UserRights Where Ids = '" + FrmPassWord.gUser + "'", AccessDatabase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        Do While rsmain.EOF <> True
            If rsmain!Descr = "Leave Application" Then
                If rsmain!Access = True Then
                    FrmMain.MnuLeaveApplication.Visible = True
                Else
                    FrmMain.MnuLeaveApplication.Visible = False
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
                    FrmMain.MnuSection.Visible = True
                Else
                    FrmMain.MnuSection.Visible = False
                End If
            ElseIf rsmain!Descr = "Updates From Machine" Then
                If rsmain!Access = True Then
                    FrmMain.UpdateMachine.Visible = True
                Else
                    FrmMain.UpdateMachine.Visible = False
                End If
            ElseIf rsmain!Descr = "Manual Shift Update" Then
                If rsmain!Access = True Then
                    FrmMain.MnuShiftUpdate.Visible = True
                Else
                    FrmMain.MnuShiftUpdate.Visible = False
                End If
            ElseIf rsmain!Descr = "Paid Holiday" Then
                If rsmain!Access = True Then
                    FrmMain.HD.Visible = True
                Else
                    FrmMain.HD.Visible = False
                End If
            ElseIf rsmain!Descr = "Requisation Entry" Then
                If rsmain!Access = True Then
                    FrmMain.mnuReqEntry.Visible = True
                Else
                    FrmMain.mnuReqEntry.Enabled = False
                End If
            ElseIf rsmain!Descr = "Employee Master" Then
                If rsmain!Access = True Then
                    FrmMain.mnuEmpMaster.Visible = True
                Else
                    FrmMain.mnuEmpMaster.Enabled = False
                End If
            
            
            ElseIf rsmain!Descr = "Contractor to Worker Payment Entry & Reco" Then
                If rsmain!Access = True Then
                    FrmMain.mnucworker.Visible = True
                Else
                    FrmMain.mnucworker.Enabled = False
                End If
            ElseIf rsmain!Descr = "Contractor Payment Entry" Then
                If rsmain!Access = True Then
                    FrmMain.mnuContPay.Visible = True
                Else
                    FrmMain.mnuContPay.Enabled = False
                End If
            ElseIf rsmain!Descr = "Salary Status Update" Then
                If rsmain!Access = True Then
                    FrmMain.mnuSStatus.Visible = True
                Else
                    FrmMain.mnuSStatus.Enabled = False
                End If
            ElseIf rsmain!Descr = "Contractor Voucher Entry" Then
                If rsmain!Access = True Then
                    FrmMain.mnuVou.Visible = True
                Else
                    FrmMain.mnuVou.Enabled = False
                End If
            
            End If
            rsmain.MoveNext
        Loop
    End If
    
    AccessDatabase.Close
        
End Function
