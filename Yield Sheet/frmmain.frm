VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.MDIForm frmmain 
   BackColor       =   &H8000000C&
   Caption         =   "Main Form"
   ClientHeight    =   4050
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   5625
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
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
         Caption         =   "GRN Entry"
      End
      Begin VB.Menu mnugtn 
         Caption         =   "Goods Transfer Note"
      End
      Begin VB.Menu mnumfgprocess 
         Caption         =   "Manufacturing Process"
      End
   End
End
Attribute VB_Name = "frmmain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
      Option Explicit
    Public userid As String
    Public mdatabase As String
    Public msqlserver As String
    Public mSoftware As String
    Public YearStDate As String
    Public YearEdDate As String
    Dim mFormOpen As Boolean
Private Sub MDIForm_Activate()
    If mFormOpen = False Then
        mFormOpen = True
        'frmmain.mnudataentry.Enabled = False
        'frmuser.Show 'heat no SSPL007 wpd
        '*****************----------------
        'For Parikh Packaging sales Challan Exe Remove comment sign from following
        'gSubtype = "OC":gEntrymode = "Add":gCompany = "PARIKH":gBranch = "HO":gYearcode = "00101042009"
        '*****************----------------
        '******** For Parikh Manufacturing Slitting Process Exe  **********
        gNonTransApplication = False:   gKnack = False: gCompany = "SURAJ"
        'gNonTransApplication = False:  gKnack = True: gCompany = "KNACK"
        gKnack = False
        'gUser = "SUPER"
        'gCompany = "SURAJ"
        'gType = "MP7": gEntrymode = "ADD": gCompany = "SURAJ": gSubtype = "MP": gYearcode = "00101042013": gBranch = "HO":  gSrl = "999999": gPrefix = Space(8)
        '*****************************************************************
        'gType = "SAG": gEntrymode = "ADD": gCompany = "PARIKH": gSubtype = "SG": gYearcode = "00101042011": gBranch = "HO":  gSrl = "999999": gPrefix = Space(8)
        'gType = "GPP": gEntrymode = "Add": gCompany = "SURAJ": gSubtype = "GT": gYearcode = "00101042013": gBranch = "HO":  gSrl = "999999": gPrefix = Space(8)
        '******** For Goods Transfer **********
        'gNonTransApplication = False
        'gType = "WDL": gEntrymode = "Delete": gCompany = "SURAJ": gSubtype = "WO": gYearcode = "00101042013": gBranch = "HO":  gSrl = "800001": gPrefix = "        "
        'gType = "WDL": gEntrymode = "ADD": gCompany = "SURAJ": gSubtype = "WO": gYearcode = "00101042013": gBranch = "HO": gSrl = "999999"
        'gType = "SGT": gEntrymode = "EDIT": gCompany = "SURAJ": gSubtype = "GT": gYearcode = "00101042012": gBranch = "HO": gSrl = "400139"
        '******************************************************************
        'For JobWork Entry
        'gType = "ISC": gEntrymode = "ADD": gCompany = "KNACK": gSubtype = "IS": gYearcode = "00101042011": gBranch = "HO": gSrl = "999999"
        'gType = "RSC": gEntrymode = "Delete": gCompany = "KNACK": gSubtype = "FS": gYearcode = "00101042011": gBranch = "HO": gSrl = "000001"
        '************Parikh Sales Challan Entry  - Remove remark to run sales challan
        'gCompany = "SURAJ"
        'gSubtype = "OC"
        'gYearcode = "00101042012"
        'gBranch = "HO"
        'gEntrymode = "Add"
        'gUser = "Super"
        'gSrl = "999999"
        'gType = "SDC"
        '************
        'gNonTransApplication = True: gCompany = "PARIKH"
        '************Suraj Work Order Entry   - Use WSL,WPL for Lot creation - Last word of type='L' = Lot WO.Type
        'gNonTransApplication = False: gCompany = "SURAJ"
        'gEntrymode = "Edit": gType = "WDL": gHWSerial = "SPL079": gBranch = "HO": gCompany = "SURAJ": gSubtype = "WO": gYearcode = "00101042013": gPrefix = "        ":  gSrl = "800001"
        'gSrl = "100035001053": gEntrymode = "Edit"
        'gUser = "SUPER"
        'gEntrymode = "ADD": gType = "WDL": gHWSerial = "SPL079": gBranch = "HO": gCompany = "SURAJ": gSubtype = "WO": gYearcode = "00101042013": gUser = "Super": gSrl = "800001"
        'gEntrymode = "ADD": gType = "WPL": gHWSerial = "SPL079": gBranch = "HO": gCompany = "SURAJ": gSubtype = "WO": gYearcode = "00101042013": gUser = "Super": gSrl = "600002"
        'gEntrymode = "ADD": gType = "MPP": gHWSerial = "SPL079": gBranch = "HO": gCompany = "SURAJ": gSubtype = "MP": gYearcode = "00101042013": gUser = "Super": gSrl = "999999"
        'gEntrymode = "ADD": gType = "GTG": gHWSerial = "SPL079": gBranch = "HO": gCompany = "SURAJ": gSubtype = "GT": gYearcode = "00101042012": gSrl = "000007"
        'gEntrymode = "EDIT": gType = "WDK": gHWSerial = "SPL079": gBranch = "HO": gCompany = "SURAJ": gSubtype = "WO": gYearcode = "00101042013": gSrl = "800002"
        'gEntrymode = "ADD": gType = "PIP": gHWSerial = "SPL079": gBranch = "HO": gCompany = "SURAJ": gSubtype = "IP": gYearcode = "00101042012": gSrl = "999999": gPrefix = "        "
        'gEntrymode = "Edit": gType = "IRW": gHWSerial = "SPL079": gBranch = "HO": gCompany = "SURAJ": gSubtype = "IP": gYearcode = "00101042013": gSrl = "200002": gPrefix = "        "
        'gEntrymode = "PRINT": gType = "RMB": gHWSerial = "SPL079": gBranch = "HO": gCompany = "SURAJ": gSubtype = "MR": gYearcode = "00101042013": gSrl = "000002": gPrefix = "        "
        
        ''****************************************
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
        
        '*** For Packing Slip Entry  Remove comment if run PackingSlip Programme
        gNonTransApplication = True
        '*********************
        gSal = "Dear " + gUser + ", "
        If gNonTransApplication = True Then
            'FrmPackingSlip.Show
            FrmYeild.Show
            'FrmInvYeild.Show
        Else
            If gSubtype = "MP" Then
                frmmfg.Show
            ElseIf gSubtype = "GT" Then
                frmgoodstrn.Show
            ElseIf gSubtype = "WO" Then
               ' If Right(gType, 1) = "L" Or gType = "WDK" Then
                If Right(gType, 1) = "L" Then
                    If UCase(gEntrymode) = "EDIT" Or UCase(gEntrymode) = "DELETE" Then
                        'If UCase(gUser) = "SUPER" Then
                            FrmLotEdit.Show
                        'Else
                        '    MsgBox "You have no rights for Edit", vbOKOnly + vbInformation
                        'End If
                    Else
                        FrmLot.Show
                    End If
                Else
                    frmworkord.Show
                End If
            ElseIf gSubtype = "OC" Then
                FrmSaleChalan.Show
            ElseIf gCompany = "KNACK" And gSubtype = "FS" Then
                FrmSubCont.Show
            ElseIf gCompany = "KNACK" And gSubtype = "IS" Then
                FrmSubCont.Show
            ElseIf gSubtype = "SG" Then
               'FrmAgreement.Show
            ElseIf gSubtype = "IP" Or gSubtype = "MR" Then
                FrmIndent.Show
            End If
        End If
    End If
   ' StatusBar1.Panels(1).text = "User : " + gUser + "   " + "Branch : " + gBranch
   ' StatusBar1.Panels(2).text =
End Sub
Private Sub mnucustproddet_Click()
    frmtransaction.Show
End Sub

Private Sub MDIForm_Load()
    mFormOpen = False
End Sub

Private Sub MDIForm_Unload(Cancel As Integer)
    deleteunusetemp
End Sub
Private Sub mnugrpentry_Click()
    frmtransaction.mtrcode = "IC"
    frmtransaction.mentryflag = "purchasechallan"
    frmtransaction.Show
End Sub
Private Sub mnugtn_Click()
    frmtransaction.mtrcode = "GT"
    frmtransaction.mentryflag = "goodstransfer"
    frmtransaction.Show
End Sub
Private Sub mnumfgprocess_Click()
    frmtransaction.mtrcode = "MP"
    frmtransaction.mentryflag = "mfgentry"
    frmtransaction.Show
End Sub
