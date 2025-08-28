VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.MDIForm Frmmain 
   BackColor       =   &H8000000C&
   Caption         =   "Main Form"
   ClientHeight    =   4050
   ClientLeft      =   225
   ClientTop       =   870
   ClientWidth     =   5625
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   3  'Windows Default
   WindowState     =   1  'Minimized
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   0
      Top             =   3675
      Width           =   5625
      _ExtentX        =   9922
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
         EndProperty
      EndProperty
   End
   Begin VB.Menu mnudataentry 
      Caption         =   "Transaction"
      Visible         =   0   'False
      Begin VB.Menu mnugrpentry 
         Caption         =   "Document Management"
      End
      Begin VB.Menu mnulic 
         Caption         =   "License Management"
      End
      Begin VB.Menu mnubillentry 
         Caption         =   "Bill of Entry"
         Visible         =   0   'False
      End
   End
   Begin VB.Menu MnuExtra 
      Caption         =   "Dashboard Extra"
      Begin VB.Menu mnuQuoteFa 
         Caption         =   "Quote Domestic"
      End
      Begin VB.Menu MnuQuoteexp 
         Caption         =   "Quote Export"
      End
      Begin VB.Menu MnuIndent 
         Caption         =   "FA Indent"
      End
      Begin VB.Menu MnuPod 
         Caption         =   "Delivery Datewise FA PO"
      End
      Begin VB.Menu mnuprj 
         Caption         =   "Projectwise FA PO"
      End
      Begin VB.Menu mnuspd 
         Caption         =   "GTN MPD TO STD"
      End
   End
End
Attribute VB_Name = "frmmain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
   Option Explicit
Private Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" ( _
                    ByVal hwnd As Long, _
                    ByVal lpOperation As String, _
                    ByVal lpFile As String, _
                    ByVal lpParameters As String, _
                    ByVal lpDirectory As String, _
                    ByVal nShowCmd As Long) As Long
Private Const SW_HIDE As Long = 0
Private Const SW_SHOWNORMAL As Long = 1
Private Const SW_SHOWMAXIMIZED As Long = 3
Private Const SW_SHOWMINIMIZED As Long = 2
    Public userid As String
    Public mDataBase As String
    Public msqlserver As String
    Public mSoftware As String
    Public YearStDate As String
    Public YearEdDate As String
    Dim mFormOpen As Boolean
Private Sub MDIForm_Activate()
    If mFormOpen = False Then
        mFormOpen = True
        'gBranch = "SLCHND"
        'frmmain.mnudataentry.Enabled = False
        'frmuser.Show 'heat no SSPL007 wpd
        '*****************----------------
        'For Parikh Packaging sales Challan Exe Remove comment sign from following
        'gSubtype = "OC":gEntrymode = "Add":gCompany = "PARIKH":gBranch = "HO":gYearcode = "00101042009"
        '*****************----------------
        '********For Parikh Manufacturing Slitting Process Exe**********
        gNonTransApplication = False:   gKnack = False: gCompany = "SURAJ"
        'gNonTransApplication = False:  gKnack = True: gCompany = "KNACK"
        gKnack = False
        'gUser = "SUPER"        'gCompany = "SURAJ"
        'gType = "WDL": gEntrymode = "ADD": gCompany = "SURAJ": gSubtype = "WO": gYearcode = "00101042015": gBranch = "HO":  gSrl = "999999": gPrefix = Space(8)
        '*****************************************************************
        'gType = "GRC": gEntrymode = "ADD": gCompany = "PARIKH": gSubtype = "GT": gYearcode = "00101042013": gBranch = "HO":  gSrl = "999999": gPrefix = Space(8)
        'gType = "GPP": gEntrymode = "Edit": gCompany = "SURAJ": gSubtype = "GT": gYearcode = "00101042013": gBranch = "HO":  gSrl = "000004": gPrefix = Space(8)
        '******** For Goods Transfer **********
        'gNonTransApplication = False
        'gType = "WDL": gEntrymode = "ADD": gCompany = "SURAJ": gSubtype = "WO": gYearcode = "00101042019": gBranch = "HO":  gSrl = "9999999": gPrefix = "        "
        'gType = "WDK": gEntrymode = "ADD": gCompany = "SURAJ": gSubtype = "WO": gYearcode = "00101042019": gBranch = "HO": gSrl = "999999": gUser = "Super"
        'gType = "SGT": gEntrymode = "EDIT": gCompany = "SURAJ": gSubtype = "GT": gYearcode = "00101042012": gBranch = "HO": gSrl = "400139"
        '******************************************************************
        'For JobWork Entry
        
        'gType- = "ISC": gEntrymode = "ADD": gCompany = "SURAJ": gSubtype = "IS": gYearcode = "00101042022": gBranch = "HO": gSrl = "999999"
        'gType = "RSC": gEntrymode = "Delete": gCompany = "KNACK": gSubtype = "FS": gYearcode = "00101042011": gBranch = "HO": gSrl = "000001"
        '************Parikh Sales Challan Entry  - Remove remark to run sales challan
        'gCompany = "SURAJ": gSubtype = "OC": gYearcode = "00101042013": gBranch = "HO": gEntrymode = "ADD"
        'gEntrymode = "Add" 'gUser = "Super"        'gSrl = "999999"        'gType = "SDC"
        '************
        'gNonTransApplication = True: gCompany = "PARIKH"
        '*********1***Suraj Work Order Entry   - Use WSL,WPL for Lot creation - Last word of type='L' = Lot WO.Type
        'gNonTransApplication = False: gCompany = "SURAJ"
        'gEntrymode = "Add": gType = "BPS": gHWSerial = "SPL079": gBranch = "HO": gCompany = "SURAJ": gSubtype = "BP": gYearcode = "00101042022": gPrefix = "        ":  gSrl = "000004"
        'gEntrymode = "ADD": gType = "WDK": gHWSerial = "SPL079": gBranch = "HO": gCompany = "SURAJ": gSubtype = "WO": gYearcode = "00101042022": gPrefix = "        ":  gSrl = "800001"
        'gEntrymode = "ADD": gType = "OCL": gHWSerial = "SPL079": gBranch = "HO": gCompany = "SURAJ": gSubtype = "OC": gYearcode = "00101042018": gUser = "Super": gSrl = "000001"
        'gEntrymode = "EDIT": gType = "WDK": gHWSerial = "SPL079": gBranch = "HO": gCompany = "SURAJ": gSubtype = "WO": gYearcode = "00101042016": gUser = "Super": gSrl = "800147"
        'gEntrymode = "ADD": gType = "MP7": gHWSerial = "SPL079": gBranch = "HO": gCompany = "SURAJ": gSubtype = "MP": gYearcode = "00101042022": gUser = "Super": gSrl = "999999"
        'gEntrymode = "ADD": gType = "GTG": gHWSerial = "SPL079": gBranch = "HO": gCompany = "SURAJ": gSubtype = "GT": gYearcode = "00101042013": gSrl = "000007"
        'gEntrymode = "ADD": gType = "WDL": gHWSerial = "SPL079": gBranch = "HO": gCompany = "SURAJ": gSubtype = "WO": gYearcode = "00101042019": gSrl = "800002"
        'gEntrymode = "ADD": gType = "SRI": gHWSerial = "SPL079": gBranch = "HO": gCompany = "SURAJ": gSubtype = "IP": gYearcode = "00101042019": gSrl = "000006": gPrefix = "        "
        'gEntrymode = "ADD": gType = "IRW": gHWSerial = "SPL079": gBranch = "HO": gCompany = "SURAJ": gSubtype = "IP": gYearcode = "00101042013": gSrl = "200006": gPrefix = "        "
        'gEntrymode = "ADD": gType = "RMS": gHWSerial = "SPL079": gBranch = "HO": gCompany = "SURAJ": gSubtype = "MR": gYearcode = "00101042019": gSrl = "200019": gPrefix = "        "
        '****************************************
        'gNonTransApplication = False
        '******************** For NCR Entry  remove comment from below line
        'gSubtype = "SG": gNonTransApplication = False
        '******************************
        If gCompany = "PARIKH" And gKnack = False Then
            frmmain.Caption = "Parikh Packaging Pvt. Ltd."
        ElseIf gKnack = True Then
            frmmain.Caption = "Knack Packaging"
        ElseIf gCompany = "SURAJ" Then
            frmmain.Caption = "Suraj Stainless Ltd."
        Else
            frmmain.Caption = "Suraj Stainless Ltd."
        End If
        
        '1111111111111*** For Packing Slip Entry  Remove comment if run PackingSlip Programme
        gNonTransApplication = True
        'f*********************
        'gSal = "Dear " + gUser + ", "
        If gNonTransApplication = True Then
          'FrmDashBoard.Show
          'FrmPassWord.Show
          'FrmPWD.Show
          ' frmNcrList.Show
           FrmDashBoard.Show
            'FrmOrderClose.Show
            'FrmPackingSlip.Show
            'FrmYeild.Show
            'FrmOrders.Show
            'FrmGRNAuthorisation.Show
            'FrmPassWord.Show
            'FrmDashBoard.Show
            'FrmNCR.Show
            'Dim MDATE As String
'                SaveSetting "MEIS", "Tfat", "Date", "31-Jan-2055"
'                Dim mDate As String
'                mDate = GetSetting("MEIS", "Tfat", "Date")
'                Dim mDateCheck As String
'                mDateCheck = DateAdd("D", 15, mDate)
'                'lblDemo.Caption = "Demo Version Expires on " + MDATE
'                'lblDemo.Visible = True
'                If DateValue(Format(mDateCheck, "DD-MMM-YYYY")) < DateValue(Format(Now, "DD-MMM-YYYY")) Then
'                    Unload Me
'                    Exit Sub
'                End If
                'Date = "29-Sep-2017"
                'ShellExecute Me.hwnd, "Open", App.Path + "\nDistribution.exe", vbNullString, "C:\", SW_SHOWNORMAL
                'Dim Result As Integer
                'Result = Shell(App.Path + "\nDistribution.exe", vbNormalFocus)
                'ShellExecute Me.hwnd, "Open", "E:\TFATERP Run\nDistribution.exe", vbNullString, "C:\", SW_SHOWNORMAL
                'Dim ProcID As Integer
                'AppActivate (Result)
'                Dim i As Double
'                For i = 1 To 5000
'                    If i = 1 Then
'                        MsgBox " Click Here "
'                        Date = "02-Oct-2017"
'                        Unload Me
'                    End If
'                Next
'                If Result <> 1 Then
'                    Date = "01-Oct-2017"
'                    Unload Me
'                End If
                

'            mDate = "14-Nov-2016"
'            Date = mDate
'            'Now = mDate
'            'MsgBox "" + CStr(Date) + "", vbOKOnly + vbInformation
'            Dim bolShell As Boolean
'            bolShell = Shell(App.Path & "\nMfg.exe", vbNormalFocus)
'            Date = FindValue("Select getdate()")
'            Unload Me
         '  FrmPassWord.Show
            
            'FrmDashBoard.Show
            'FrmGRNAddon.Show
            'FrmAddonWO.Show
            'FrmItemUpload.Show
            'FrmOrderClose.Show
           ' FrmPOUpdate.Show
          '  FrmItemUpdateF.Show
            'Unload frmmain
            'Form1.Show
            '                Dim mD As Date, md1 As Date
            '                mD = ReadFile1(App.Path + "\Tfat.Inf")
            '                md1 = mD
            '                If CStr(mD) <> "" Then
            '                     mD = DateAdd("d", 7, Format(mD, "dd-MMM-yyyy"))
            '                End If
            '                If CStr(mD) = "" Then
            '                     Unload FrmDashBoard
            '                     Unload frmmain
            '                End If
                            'Dim a As String, b As String
                            'a = DateValue(mD)
                            'b = DateValue(Now)
            '                Dim mCurr As Date
            '                mCurr = Format(Now, "DD-MMM-YYYY")
            '                If mCurr > mD Then
            '                     Unload FrmDashBoard
            '                     Unload frmmain
            '                Else
            '                     frmmain.StatusBar1.Panels(1).text = FrmDashBoard.lblExp.Caption + " " + CStr(md1)
            '                     FrmDashBoard.Show
            '
            '                End If
            'FrmDocumentManagement.Show
            'FrmGatePass.Show
            'FrmPayslip.Show
        Else
            If gSubtype = "MP" Then
               ' frmmfg.Show
            ElseIf gSubtype = "GT" Then
               ' frmgoodstrn.Show
            ElseIf gSubtype = "WO" Then
               ' If Right(gType, 1) = "L" Or gType = "WDK" Then
                If Right(gType, 1) = "L" Then
                    If UCase(gEntrymode) = "EDIT" Or UCase(gEntrymode) = "DELETE" Then
                        'If UCase(gUser) = "SUPER" Then
                           ' FrmLotEdit.Show
                        'Else
                        '    MsgBox "You have no rights for Edit", vbOKOnly + vbInformation
                        'End If
                    Else
                       ' FrmLot.Show
                    End If
                Else
                   ' frmworkord.Show
                End If
            ElseIf gSubtype = "OC" Then
               ' FrmSaleChalan.Show
            ElseIf gCompany = "KNACK" And gSubtype = "FS" Then
                'FrmSubCont.Show
            ElseIf gCompany = "SURAJ" And gSubtype = "IS" Then
               ' FrmSubCont.Show
            ElseIf gSubtype = "SG" Then
               'FrmAgreement.Show
            ElseIf gSubtype = "IP" Then
               ' FrmIndent.Show
            ElseIf gSubtype = "MR" Then
                'FrmIndentMR.Show
            ElseIf gSubtype = "BP" Then
              '  FrmReceipt.Show
            End If
        End If
    End If
    'StatusBar1.Panels(1).text = "User : " + gUser
    'StatusBar1.Panels(2).text = "Branch : " + gBranch
End Sub


Private Sub MDIForm_Load()
    mFormOpen = False
End Sub

Private Sub MDIForm_Unload(Cancel As Integer)
    deleteunusetemp
End Sub


Private Sub MnuIndent_Click()
    FrmDashBoard.FAIndent_Click
End Sub

Private Sub MnuPod_Click()
    FrmDashBoard.CmdPOFADEL_Click
End Sub

Private Sub mnuprj_Click()
    FrmDashBoard.CmdPOFA_Click
End Sub

Private Sub MnuQuoteexp_Click()
    FrmDashBoard.Command2_Click
End Sub

Private Sub mnuQuoteFa_Click()
    FrmDashBoard.CmdQuoteFA_Click
End Sub

Private Sub mnuspd_Click()
    FrmDashBoard.Command6_Click
    
End Sub
