VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Begin VB.MDIForm FrmMain 
   Appearance      =   0  'Flat
   BackColor       =   &H00808080&
   Caption         =   "Vertical Software"
   ClientHeight    =   3045
   ClientLeft      =   225
   ClientTop       =   870
   ClientWidth     =   4560
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin ComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   0
      Top             =   11700
      Width           =   22800
      _ExtentX        =   40217
      _ExtentY        =   661
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   3
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   3881
            MinWidth        =   3881
            TextSave        =   ""
            Key             =   ""
            Object.Tag             =   ""
         EndProperty
         BeginProperty Panel2 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   3881
            MinWidth        =   3881
            TextSave        =   ""
            Key             =   ""
            Object.Tag             =   ""
         EndProperty
         BeginProperty Panel3 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   3881
            MinWidth        =   3881
            TextSave        =   ""
            Key             =   ""
            Object.Tag             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu File 
      Caption         =   "&File"
      Index           =   0
      Begin VB.Menu Exit 
         Caption         =   "&Exit"
      End
   End
   Begin VB.Menu Transaction 
      Caption         =   "&Transactions"
      Begin VB.Menu txtupdate 
         Caption         =   "&Upload txt File"
      End
      Begin VB.Menu mnunsefile 
         Caption         =   "U&pdate txt File NSE"
      End
      Begin VB.Menu mnufuture 
         Caption         =   "Update txt file Future"
      End
      Begin VB.Menu mnuDelete 
         Caption         =   "&Update Itemmaster"
         Visible         =   0   'False
      End
      Begin VB.Menu mnubhav 
         Caption         =   "&Bhav Copy Update"
      End
      Begin VB.Menu Mnupurch 
         Caption         =   "&Purchase Update from Excel"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuSales 
         Caption         =   "&Sales Update from Excel"
         Visible         =   0   'False
      End
      Begin VB.Menu mnustock 
         Caption         =   "&Opening Stock update from Excel"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuBank 
         Caption         =   "&Bank Update from Excel"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuCash 
         Caption         =   "&Cash Update from Excel"
         Visible         =   0   'False
      End
      Begin VB.Menu mnujvupdate 
         Caption         =   "&JV Update from Excel"
         Visible         =   0   'False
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
        GetUserData
    End If
End Sub

Private Sub mnuBank_Click()
    FrmBankUpate.Show
End Sub

Private Sub mnubhav_Click()
    FrmBhav.Show
End Sub

Private Sub mnuCash_Click()
    FrmCashUpate.Show
End Sub

Private Sub mnuDelete_Click()
    FrmItemmaster.Show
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
Private Function GetUserData()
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
End Function

Private Sub mnufuture_Click()
    FrmFUpdate.Show
End Sub

Private Sub mnujvupdate_Click()
    FrmJVUpate.Show
End Sub

Private Sub mnunsefile_Click()
    FrmSalesPurch.Show
End Sub

Private Sub Mnupurch_Click()
    FrmPurchaseUpate.Show
End Sub

Private Sub mnuSales_Click()
    FrmSalesUpate.Show
End Sub

Private Sub mnustock_Click()
    FrmStockUpate.Show
End Sub

Private Sub txtupdate_Click()
    FrmAttenUpdate.Show
End Sub
