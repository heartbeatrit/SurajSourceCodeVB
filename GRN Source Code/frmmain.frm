VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.MDIForm frmmain 
   BackColor       =   &H0080FFFF&
   Caption         =   "Main Form"
   ClientHeight    =   4050
   ClientLeft      =   225
   ClientTop       =   555
   ClientWidth     =   5625
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   495
      Left            =   0
      TabIndex        =   0
      Top             =   3555
      Width           =   5625
      _ExtentX        =   9922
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
End
Attribute VB_Name = "frmmain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
    Option Explicit
    Public YearStDate As String
    Public YearEdDate As String
    Public userid As String
    Public mdatabase As String
    Public msqlserver As String
    Public msoftware As String
    Public gDataBaseGenStr As String
    Dim mFormOpen As Boolean
'Public gDataBaseGenStr As String
Private Sub MDIForm_Activate()
    If mFormOpen = False Then
        mFormOpen = True
        'frmmain.mnudataentry.Enabled = False
        'frmuser.Show
       ' gBranch = "HO": gSubtype = "IC": gType = "GSM": gEntrymode = "Edit": gYearcode = "00101042021": gSrl = "1000001": gPrefix = "        "
       ' 'FrmPassWord.Show
       ' gBranch = "SLCHND"
        gBranch = "HO"
        frmpurchase.Show
    End If
End Sub
Private Sub MDIForm_Load()
    CnnDatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb"
    Dim rsmain As New ADODB.Recordset
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", CnnDatabase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        mdatabase = rsmain.Fields("databasename")
        msqlserver = rsmain.Fields("servername")
        msoftware = rsmain.Fields("software")
        gBranch = rsmain.Fields("branch")
        gHWSerial = rsmain.Fields("hwserial")
        gHWSerial2 = rsmain.Fields("hwserial2")
        YearStDate = rsmain.Fields("yearstdate")
        YearEdDate = rsmain.Fields("yeareddate")
        gNature001 = rsmain.Fields("nature001")
        gnTfatSet = rsmain.Fields("ntfatset")
        gDataBaseGenStr = gnTfatSet + ".DBO."
    End If
    'gYearcode = "0010104" + Trim(Str(Year(YearStDate)))
    rsmain.Close
    CnnDatabase.Close
    Dim mconnstr As String
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;Password=;server=" + msqlserver + ";Initial Catalog=" + mdatabase
    CnnDatabase.ConnectionString = mconnstr
    CnnDatabase.Open
    CnnDatabase.CommandTimeout = 500
    controlparachecking
    mFormOpen = False
   ' FrmPassWord.Show
End Sub
Private Sub mnucustproddet_Click()
        frmtransaction.Show
End Sub
Private Sub MDIForm_Unload(Cancel As Integer)
        deleteunusetemp
End Sub
Private Sub mnugrpentry_Click()
        frmtransaction.mtrcode = "IC"
        frmtransaction.mentryflag = "purchasechallan"
        frmtransaction.Show
End Sub
