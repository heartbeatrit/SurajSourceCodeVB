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
      Height          =   495
      Left            =   0
      TabIndex        =   0
      Top             =   11880
      Width           =   22800
      _ExtentX        =   40217
      _ExtentY        =   873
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
        'frmuser.Show
        '*****************----------------
        'For Parikh Packaging sales Challan Exe Remove comment sign from following
        'gSubtype = "OC"
        'gEntrymode = "Add"
        'gCompany = "PARIKH"
        'gBranch = "HO"
        'gYearcode = "00101042009"
        '********For Parikh Manufacturing Slitting Process Exe  *********
        ''gNonTransApplication = False:   gKnack = False: gCompany = "PARIKH"
        gNonTransApplication = False:
        gKnack = True: gCompany = "SURAJ"
        'gNonTransApplication = True:
        'gBranch = "KPPL00"
        'If Branch is Packaging 1 then Remove comment from below line
        'gBranch = "000003"
        'If Branch is KNACK PACKAGING PVT. LTD. then Remove comment from below line
        'gBranch = "HO"
        'gBranch = "HO"
        'gUser = "Super"
        'gKnack = False
        'gCompany = "GOLF"
        'gType = "OCD": gEntrymode = "ADD": gCompany = "KNACK": gSubtype = "OC": gYearcode = "00101042013": gBranch = "Ho":  gSrl = "999999": gPrefix = Space(8)
        '*****************************************************************
        'gType = "SAG": gEntrymode = "ADD": gCompany = "PARIKH": gSubtype = "SG": gYearcode = "00101042011": gBranch = "HO":  gSrl = "999999": gPrefix = Space(8)
        '******** For Goods Transfer *************************************
        'gNonTransApplication = False
        'gType = "G01": gEntrymode = "ADD": gCompany = "KNACK": gSubtype = "GT": gYearcode = "00101042013": gBranch = "HO":  gSrl = "999999": gPrefix = Space(8)
        'gUser = "JIGS"
        'gType = "MFG": gEntrymode = "ADD": gCompany = "KNACK": gSubtype = "MP": gYearcode = "00101042013": gBranch = "HO": gSrl = "999999": gPrefix = Space(8)
        'gType = "GRT": gEntrymode = "ADD": gCompany = "KNACK": gSubtype = "GT": gYearcode = "00101042013": gBranch = "Ho": gSrl = "999999": gPrefix = Space(8)
        'gType = "CAS": gEntrymode = "ADD": gCompany = "GOLF": gSubtype = "MP": gYearcode = "00101042012": gBranch = "GC0000": gSrl = "999999": gPrefix = Space(8)
         '****************************************************************
        'For JobWork Entry
        'gType = "ISC": gEntrymode = "ADD": gCompany = "SURAJ": gSubtype = "IS": gYearcode = "00101042022": gBranch = "HO": gSrl = "999999": gPrefix = Space(8)
        'gType = "ISU": gEntrymode = "PRINT": gCompany = "KNACK": gSubtype = "IS": gYearcode = "00101042013": gBranch = "HO": gSrl = "000003": gPrefix = Space(8)
        'gType = "IFS": gEntrymode = "ADD": gCompany = "KNACK": gSubtype = "IS": gYearcode = "00101042012": gBranch = "HO": gSrl = "999999": gPrefix = Space(8)
        'gType = "RSC": gEntrymode = "Add": gCompany = "SURAJ": gSubtype = "FS": gYearcode = "00101042020": gBranch = "HO": gSrl = "000001": gPrefix = Space(8)
        'gType = "RSJ": gEntrymode = "EDIT": gCompany = "KNACK": gSubtype = "FS": gYearcode = "00101042013": gBranch = "HO": gSrl = "000002": gPrefix = Space(8)
        '************ Parikh Sales Challan Entry  - Remove remark to run sales challan
        'gCompany = "KNACK"
        'gSubtype = "OC"
        'gYearcode = "00101042012"
        'gBranch = "HO"
        'gEntrymode = "Add"
        'gUser = "Super"
        'gSrl = "000001"
        'gType = "OCL"
        '************
        'gNonTransApplication = True: gCompany = "PARIKH"
        '************Suraj Work Order Entry   - Use WSL,WPL for Lot creation - Last word of type='L' = Lot WO.Type
        'gNonTransApplication = False: gCompany = "SURAJ"
        'gEntrymode = "Add": gType = "WSL": gHWSerial = "SPL079": gBranch = "HO": gCompany = "SURAJ": gSubtype = "WO": gYearcode = "00101042010": gPrefix = "        ": gSrl = "100035001053": gEntrymode = "Edit"
        'gEntrymode = "Add": gType = "WST": gHWSerial = "SPL079": gBranch = "HO": gCompany = "SURAJ": gSubtype = "WO": gYearcode = "00101042010"
        '****************************************
        'gNonTransApplication = False
        '******************** For NCR Entry  remove comment from below line
        'gSubtype = "SG": gNonTransApplication = False
        '************************************************************************************************
        '***********************************************************************************************
        'Production Planning
       ' gType = "PLN": gEntrymode = "ADD": gCompany = "GOLF": gSubtype = "PP": gYearcode = "00101042014": gBranch = "GC0000": gSrl = "000000": gPrefix = Space(8)
        If gCompany = "PARIKH" And gKnack = False Then
            frmmain.Caption = "Parikh Packaging Pvt. Ltd."
        ElseIf gKnack = True And gCompany = "KNACK" Then
            frmmain.Caption = "Knack Packaging"
        ElseIf gCompany = "SURAJ" Then
            frmmain.Caption = "Suraj Stainless Ltd."
        ElseIf gCompany = "GOLF" Then
            frmmain.Caption = "Golf Ceramics Ltd."
        Else
            frmmain.Caption = "Suraj Stainless Ltd."
        End If
        '*** For Packing Slip Entry  Remove comment if run PackingSlip Programme
        gNonTransApplication = True
        '*********************
        'gYearcode = "00101042011"
        gSal = "Dear " + gUser + ", "
        
        If gNonTransApplication = False Then
           ' FrmPackingSlip.Show
         '  FrmReportNameChange.Show
        Else
            If gSubtype = "MP" Then
                FrmMfg.Show
            ElseIf gSubtype = "GT" Then
                frmgoodstrn.Show
            ElseIf gSubtype = "WO" Then
                If Right(gType, 1) = "L" Then
                    FrmLot.Show
                Else
                    frmworkord.Show
                End If
            ElseIf gCompany = "KNACK" And gSubtype = "OC" Or gCompany = "KNACK" And gSubtype = "OC" Then
                FrmSaleChalan.Show
            ElseIf gCompany = "SURAJ" And gSubtype = "FS" Then
                FrmSubCont.Show
            ElseIf gCompany = "SURAJ" And gSubtype = "IS" Then
                FrmSubCont.Show
            ElseIf gSubtype = "SG" Then
               'FrmAgreement.Show
            ElseIf gCompany = "GOLF" And gSubtype = "PP" Then
                FrmProductionPlanning.Show
            End If
        End If
    End If
End Sub
Private Sub mnucustproddet_Click()
    frmtransaction.Show
End Sub
Private Sub MDIForm_Load()
    mFormOpen = False
End Sub
Private Sub MDIForm_Unload(Cancel As Integer)
    deleteunusetemp
    'Unload frmmain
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
