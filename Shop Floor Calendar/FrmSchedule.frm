VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmSchedule 
   BackColor       =   &H00FFFFFF&
   Caption         =   "Suraj Stainless Ltd."
   ClientHeight    =   9210
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   13110
   ClipControls    =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   9210
   ScaleWidth      =   13110
   WindowState     =   2  'Maximized
   Begin VB.TextBox txtValue 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   8040
      TabIndex        =   37
      Top             =   4680
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox txtDeliveryDateRM 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   3240
      Locked          =   -1  'True
      TabIndex        =   36
      Top             =   3960
      Width           =   1455
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   495
      Left            =   1320
      TabIndex        =   29
      Top             =   2640
      Width           =   3375
      Begin VB.OptionButton optPlant 
         BackColor       =   &H00FFFFFF&
         Caption         =   "SPD"
         Height          =   495
         Index           =   3
         Left            =   2520
         Style           =   1  'Graphical
         TabIndex        =   34
         Top             =   0
         Width           =   855
      End
      Begin VB.OptionButton optPlant 
         BackColor       =   &H00FFFFFF&
         Caption         =   "MPD"
         Height          =   495
         Index           =   2
         Left            =   1680
         Style           =   1  'Graphical
         TabIndex        =   33
         Top             =   0
         Width           =   855
      End
      Begin VB.OptionButton optPlant 
         BackColor       =   &H00FFFFFF&
         Caption         =   "STD"
         Height          =   495
         Index           =   1
         Left            =   840
         Style           =   1  'Graphical
         TabIndex        =   32
         Top             =   0
         Width           =   855
      End
      Begin VB.OptionButton optPlant 
         BackColor       =   &H00FFFFFF&
         Caption         =   "WPD"
         Height          =   495
         Index           =   0
         Left            =   0
         Style           =   1  'Graphical
         TabIndex        =   31
         Top             =   0
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Option1"
         Height          =   495
         Left            =   0
         Style           =   1  'Graphical
         TabIndex        =   30
         Top             =   0
         Width           =   855
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   3255
      Left            =   240
      TabIndex        =   25
      Top             =   5160
      Width           =   10215
      _ExtentX        =   18018
      _ExtentY        =   5741
      _Version        =   393216
      Cols            =   3
      RowHeightMin    =   500
      BackColorBkg    =   16777215
      WordWrap        =   -1  'True
      MergeCells      =   1
      AllowUserResizing=   3
      Appearance      =   0
      FormatString    =   "Process  |   Machine Name   |   Hourly Prod. Capacity"
      _NumberOfBands  =   1
      _Band(0).Cols   =   3
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridPurch 
      Height          =   1335
      Left            =   5160
      TabIndex        =   24
      Top             =   3000
      Width           =   7455
      _ExtentX        =   13150
      _ExtentY        =   2355
      _Version        =   393216
      Cols            =   7
      FixedCols       =   0
      BackColorBkg    =   16777215
      WordWrap        =   -1  'True
      AllowUserResizing=   3
      Appearance      =   0
      FormatString    =   "Ind. No.  |     Date    |    Qty.    | P.o. No.        |    Date    |  Qty.      |  Delivery Date"
      _NumberOfBands  =   1
      _Band(0).Cols   =   7
   End
   Begin VB.TextBox txtQty2 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   11280
      Locked          =   -1  'True
      TabIndex        =   23
      Top             =   2040
      Width           =   1575
   End
   Begin VB.TextBox txtQty 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   11280
      Locked          =   -1  'True
      TabIndex        =   22
      Top             =   1560
      Width           =   1575
   End
   Begin VB.TextBox txtItem 
      Appearance      =   0  'Flat
      Height          =   855
      Left            =   6240
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   19
      Text            =   "FrmSchedule.frx":0000
      Top             =   1560
      Width           =   3975
   End
   Begin VB.TextBox txtName 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   960
      Locked          =   -1  'True
      TabIndex        =   17
      Top             =   1560
      Width           =   3975
   End
   Begin VB.TextBox txtSrl 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   4200
      Locked          =   -1  'True
      TabIndex        =   15
      Top             =   960
      Width           =   1695
   End
   Begin VB.TextBox txtSno 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   6720
      Locked          =   -1  'True
      TabIndex        =   14
      Top             =   960
      Width           =   855
   End
   Begin VB.TextBox txtDocDate 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   8880
      Locked          =   -1  'True
      TabIndex        =   13
      Top             =   960
      Width           =   1335
   End
   Begin VB.TextBox txtDeliverDate 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   11760
      Locked          =   -1  'True
      TabIndex        =   12
      Top             =   960
      Width           =   1215
   End
   Begin VB.Frame FrameHeader 
      BackColor       =   &H00404040&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   615
      Left            =   -240
      TabIndex        =   10
      Top             =   0
      Width           =   20000
      Begin VB.Shape Shape3 
         BorderColor     =   &H000000FF&
         FillColor       =   &H00000080&
         Height          =   15
         Left            =   0
         Top             =   600
         Width           =   15000
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Production Schedule Define against Sales order Delivery Date  (Shop Floor Calender)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   480
         TabIndex        =   11
         Top             =   120
         Width           =   11655
      End
   End
   Begin VB.Frame FrameFooter 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   0
      TabIndex        =   0
      Top             =   8520
      Width           =   24015
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   11910
         TabIndex        =   1
         Top             =   120
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Enabled         =   0   'False
         Picture         =   "FrmSchedule.frx":0006
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2229708
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   10800
         TabIndex        =   2
         Top             =   120
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Enabled         =   0   'False
         Picture         =   "FrmSchedule.frx":0560
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2229708
      End
      Begin XButtons.XButton cmdGenerate 
         Height          =   465
         Left            =   240
         TabIndex        =   3
         Top             =   120
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Generate Production Schedule"
         Picture         =   "FrmSchedule.frx":0ABA
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2229708
      End
      Begin XButtons.XButton cmdTotal 
         Height          =   465
         Left            =   2880
         TabIndex        =   4
         Top             =   120
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "Click Here To Show Total And Validation"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2229708
      End
      Begin XButtons.XButton chkAvailable 
         Height          =   465
         Left            =   6480
         TabIndex        =   38
         Top             =   120
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "Check Availability"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2229708
      End
      Begin VB.Line Line2 
         X1              =   -240
         X2              =   20000
         Y1              =   0
         Y2              =   0
      End
   End
   Begin XButtons.XButton cmdPickorder 
      Height          =   465
      Left            =   240
      TabIndex        =   9
      Top             =   840
      Width           =   2535
      _ExtentX        =   4471
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "Click Here To Pick order "
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2163764
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Production Will be Start From"
      Height          =   375
      Index           =   2
      Left            =   360
      TabIndex        =   35
      Top             =   3960
      Width           =   3015
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Plant"
      Height          =   375
      Index           =   0
      Left            =   360
      TabIndex        =   28
      Top             =   2760
      Width           =   855
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Production Schedule Entry"
      Height          =   375
      Index           =   9
      Left            =   240
      TabIndex        =   27
      Top             =   4680
      Width           =   4095
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Purchase Inent And Purchase order detail"
      Height          =   375
      Index           =   8
      Left            =   5160
      TabIndex        =   26
      Top             =   2640
      Width           =   6495
   End
   Begin VB.Line Line3 
      X1              =   0
      X2              =   20000
      Y1              =   4560
      Y2              =   4560
   End
   Begin VB.Line Line1 
      X1              =   -240
      X2              =   20000
      Y1              =   2520
      Y2              =   2520
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Qty."
      Height          =   375
      Index           =   7
      Left            =   10560
      TabIndex        =   21
      Top             =   2040
      Width           =   1095
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Qty."
      Height          =   375
      Index           =   6
      Left            =   10560
      TabIndex        =   20
      Top             =   1560
      Width           =   1095
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Product"
      Height          =   375
      Index           =   5
      Left            =   5400
      TabIndex        =   18
      Top             =   1560
      Width           =   1095
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Party"
      Height          =   375
      Index           =   0
      Left            =   240
      TabIndex        =   16
      Top             =   1560
      Width           =   1095
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Delivery Date :"
      Height          =   375
      Index           =   4
      Left            =   10440
      TabIndex        =   8
      Top             =   960
      Width           =   1575
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Sno"
      Height          =   375
      Index           =   3
      Left            =   6240
      TabIndex        =   7
      Top             =   960
      Width           =   1215
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "order Date"
      Height          =   375
      Index           =   2
      Left            =   7680
      TabIndex        =   6
      Top             =   960
      Width           =   1455
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "order Srl."
      Height          =   375
      Index           =   1
      Left            =   3120
      TabIndex        =   5
      Top             =   960
      Width           =   1095
   End
End
Attribute VB_Name = "FrmSchedule"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim msqlstr As String, mRow As Integer, mPlant As String, mStr As String
    Dim mordType As String, mordPrefix As String, mordSrl As String, mordSno As String, mordYearCode As String, mordItem As String
    Dim i As Integer, n As Integer, mCol As Integer, mEntryMode As String
    Dim mPono As String, mPoDelyDate As String
    '
    'Important notes
    'Base Table = Production  All data set as Production Planning
    'Required field in <Production> Table
    'Store --> Production.Store
    'Machine --> Production.Machine <<open new field>>
    'Hourly Production Capacity -> Production.Rateon
    'Schedule Date --> Production.DelyDate
    'Schedule no <1 to 10> --> Production.zQty1
    'Time From --> Production.zQty2
    'Time To   --> Production.zQty3
    'Prod.Qty  --> Production.Qty
    'order No. --> QtyEqsn   (YearCode+Type+Prefix+Sno+Srl)
    '
    '
    'Process is defined as store
    'Sequence of Process<Store> is defined in Store.Adrl3
    'e.g. for WPD --> Tubemill 1, Annealing 2, straightening 3
    '
    '
    'We have to put postsave query in Purchase order entry for
    'store ordersStk.DelyDate=DelySch.DelyDate
    'Same as sales order
    
Private Sub cmdCancel_Click()
    cmdSave.Enabled = False
    cmdCancel.Enabled = False
    mEntryMode = ""
    Grid.Rows = 3
    Grid.Rows = 4
    Grid.FixedRows = 3
    GridPurch.Rows = 1: GridPurch.Rows = 2: GridPurch.FixedRows = 1: GridPurch.Enabled = True
    txtItem.Text = "": txtDeliverDate.Text = "": txtDeliveryDateRM.Text = "": txtItem.Text = ""
    txtName.Text = "": txtQty.Text = "": txtQty2.Text = "": txtSno.Text = "": txtSrl.Text = ""
    txtValue.Visible = False
End Sub

Private Sub cmdGenerate_Click()
    ScheduleDetail
End Sub

Private Sub cmdPickorder_Click()
    mStr = ""
    With FrmPickData
        .Show vbModal
        If .Tag <> "" Then
            mStr = .Tag
        End If
    End With
    Unload FrmPickData
    
    If mStr = "" Then Exit Sub
    
    'Fetch order detail
    Dim rsord As New ADODB.Recordset
    OpenRsView rsord, "ordersStk", "YearCode+Type+Prefix+Srl+Sno='" + mStr + "' and Branch='" + gBranch + "'"
    If rsord.EOF = False Then
        txtSrl.Text = rsord!Type + " " + rsord!Srl
        txtSno.Text = rsord!Sno
        txtDocDate.Text = rsord!DocDate
        txtDeliverDate.Text = rsord!DeliveryDate
        txtQty.Text = CStr(rsord!Qty) + "  " + rsord!Unit
        txtQty2.Text = CStr(rsord!Qty2) + " " + rsord!Unit2
        txtName.Text = FindValue("Select IsNull(Name,'') from Master where Code='" + rsord!Party + "'")
        txtItem.Text = rsord!Code + " - " + FindValue("Select IsNull(Name,'') from ItemMaster where Code='" + rsord!Code + "'")
        txtItem.Text = txtItem.Text + "  --> Allocation . Grade : " + rsord!xGrade + "  od : " + rsord!xod + " Thick : " + rsord!xThk + "  Length : " + rsord!xLength
        txtItem.Tag = rsord!Code
        
        mordYearCode = rsord!YearCode
        mordType = rsord!Type
        mordPrefix = rsord!Prefix
        mordSrl = rsord!Srl
        mordSno = rsord!Sno
        mordItem = rsord!Code
    End If
    rsord.Close
    
    'Fetch Indent Detail
    GridPurch.Rows = 1
    Dim mWoNumber As String
    mWoNumber = FindValue("Select IsNull(YearCode+Type+Prefix+Sno+Srl,'') from Workorder where WoParent='" + mordYearCode + mordType + mordPrefix + mordSno + mordSrl + "'")
    If mWoNumber <> "" Then
        Dim rsInd As New ADODB.Recordset, rsPurch As New ADODB.Recordset
        OpenRsView rsInd, "IndentStk", "WoNumber='" + mWoNumber + "'", , "Code,Qty,DocDate,YearCode,Type,Prefix,Srl,Sno"
        If rsInd.EOF = False Then
            rsInd.MoveFirst
            Do While rsInd.EOF = False
                GridPurch.AddItem rsInd!Type + rsInd!Srl + vbTab + DDmmyyyy(rsInd!DocDate) + vbTab + CStr(rsInd!Qty)
                mRow = GridPurch.Rows - 1
                OpenRsView rsPurch, "ordersStk", "IndNumber='" + rsInd!YearCode + rsInd!Type + rsInd!Prefix + rsInd!Sno + rsInd!Srl + "'", , "Code,Qty,DocDate,YearCode,Type,Prefix,Srl,Sno,DeliveryDate"
                If rsPurch.EOF = False Then
                    GridPurch.TextMatrix(mRow, 3) = rsPurch!Type + " " + rsPurch!Srl
                    GridPurch.TextMatrix(mRow, 4) = DDmmyyyy(rsPurch!DocDate)
                    GridPurch.TextMatrix(mRow, 5) = rsPurch!Qty
                    GridPurch.TextMatrix(mRow, 6) = DDmmyyyy(rsPurch!DeliveryDate)
                    rsPurch.MoveNext
                    Do While rsPurch.EOF = False
                        GridPurch.AddItem rsInd!Type + rsInd!Srl + vbTab + DDmmyyyy(rsInd!DocDate) + vbTab + CStr(rsInd!Qty) + vbTab _
                            & rsPurch!Type + " " + rsPurch!Srl + vbTab + DDmmyyyy(rsPurch!DocDate) + vbTab + CStr(rsPurch!Qty) + vbTab + DDmmyyyy(rsPurch!DelyDate)
                        rsPurch.MoveNext
                    Loop
                End If
                rsPurch.Close
                rsInd.MoveNext
            Loop
        End If
        rsInd.Close
    End If
    If GridPurch.Rows = 1 Then GridPurch.Rows = 2
    GridPurch.FixedRows = 1
End Sub

Private Sub cmdSave_Click()
    If mordYearCode = "" Or mordType = "" Or mordPrefix = "" Or mordSrl = "" Or mordSno = "" Then
        MsgBox "order not select proper", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    'Checking Entry Wise time & Date validation
    
    If CheckTotal() = False Then Exit Sub
    
    Dim mRevNo As String, rsPrd As New ADODB.Recordset
    mRevNo = FindValue("Select IsNull(Max(Revno),'') from Production where QtyEqsn='" + mordYearCode + mordType + mordPrefix + mordSno + mordSrl + "'")
    If mRevNo <> "" Then
        mRevNo = CStr(Val(mRevNo) + 1)
    Else
        mRevNo = "0"
    End If
    
    Dim mSrl As String
    mSrl = FindValue("Select IsNull(Max(Srl),'') From Production where Type='PLN' and Prefix=Space(8) and YearCode='" + gYearcode + "'")
    mSrl = Space(6 - Len(CStr(Val(mSrl) + 1))) + CStr(Val(mSrl) + 1)
    mSrl = Replace(mSrl, " ", "0")
    
    CnnDatabase.BeginTrans
    
    'Append Data in ProductionRev
    If mEntryMode = "E" Then
        rsPrd.CursorLocation = adUseClient
        rsPrd.Open "Select * from Production where QtyEqsn='" + mordYearCode + mordType + mordPrefix + mordSno + mordSrl + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        If rsPrd.EOF = False Then
            Dim rsRev As New ADODB.Recordset
            rsRev.CursorLocation = adUseClient
            rsRev.Open "Select * from ProductionRev where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
            
            rsPrd.MoveFirst
            Do While rsPrd.EOF = False
                rsRev.AddNew
                nullvaluechange rsPrd
                For i = 0 To rsRev.Fields.Count - 1
                    For n = 0 To rsPrd.Fields.Count - 1
                        If rsPrd.Fields(n).Name = rsRev(i).Name Then
                            rsRev.Fields(i).Value = rsPrd.Fields(n).Value
                            Exit For
                        End If
                    Next
                Next
                rsRev.Update
                rsPrd.MoveNext
            Loop
            rsRev.Close
        End If
        rsPrd.Close
        
        CnnDatabase.Execute "Delete From Production where QtyEqsn='" + mordYearCode + mordType + mordPrefix + mordSno + mordSrl + "'"
    End If
    
    Dim mSno As String, mMachine As String, mDate As String, x As Integer, mStore As String
    mDate = Format(FindValue("Select getdate()"), "dd-mmm-yyyy")
    With rsPrd
        mSno = "00000"
        .Open "Select * from Production where 1=2", CnnDatabase, adOpenKeyset, adLockOptimistic, adCmdText
        n = 7  'Changed n = 4
        For x = Grid.FixedRows To Grid.Rows - 1
            For i = 1 To 10
                If Val(Grid.TextMatrix(x, n + 2)) > 0 Then
                    If Grid.TextMatrix(x, n) <> "" Then
                        If Val(Grid.TextMatrix(x, n + 2)) = 0 Then
                            MsgBox Grid.TextMatrix(x, 1) + "'s Production Schedule " + CStr(i) + " Qty. not entered. Can't accept", vbOKOnly + vbInformation
                            CnnDatabase.RollbackTrans
                            rsPrd.Close
                            Exit Sub
                        End If
                        
                        If IsDate(Grid.TextMatrix(x, n)) = False Then
                            MsgBox Grid.TextMatrix(x, 1) + "'s Production Schedule " + CStr(i) + " Date is wrong. Can't accept", vbOKOnly + vbInformation
                            CnnDatabase.RollbackTrans
                            rsPrd.Close
                            Exit Sub
                        End If
                        
                        mSno = FindSno(mSno)
                        mMachine = Grid.TextMatrix(x, 1)
                        mStore = FindValue("Select IsNull(Code,'') from Stores where Name='" + Grid.TextMatrix(x, 0) + "' and Branch='" + gBranch + "'")
                        
                        .AddNew
                        nullvaluechange rsPrd
                        !Branch = gBranch
                        !MainType = "IV"
                        !SubType = "PP"
                        !YearCode = gYearcode
                        !Type = "PLN"
                        !Prefix = Space(8)
                        !Srl = mSrl
                        !Sno = mSno
                        !DocDate = mDate
                        !Code = txtItem.Tag
                        !QtyEqsn = mordYearCode + mordType + mordPrefix + mordSno + mordSrl
                        !Machine = mMachine
                        !Store = mStore
                        !RevNo = mRevNo
                        !RevDate = mDate
                        
                        !DelyDate = Format(Grid.TextMatrix(x, n), "dd-mmm-yyyy")
                        !Qty = Val(Grid.TextMatrix(x, n + 2))
                        !zQty2 = Grid.TextMatrix(x, n + 1)
                        !zQty3 = Grid.TextMatrix(x, n + 2)
                        .Update
                    End If
                End If
                n = n + 3
            Next
        Next
        .Close
    End With
    
    CnnDatabase.CommitTrans
    
    cmdCancel_Click
End Sub

Private Function CheckTotal() As Boolean
    CheckTotal = True
    Dim x As Integer, mTotal As Currency
    n = 7  'Changed n = 4
    With Grid
        For i = .FixedRows To .Rows - 1
            mTotal = 0
            For x = 1 To 10
                .TextMatrix(i, n + 1) = ""
                If .TextMatrix(i, n) <> "" Then
                    If IsDate(.TextMatrix(i, n)) = True Then
                        .TextMatrix(i, n + 1) = Val(.TextMatrix(i, 3)) - Val(FindValue("Select IsNull(sum(Qty),0) from Production where Code='" + txtItem.Tag + "' and QtyEqsn<>'" + mordYearCode + mordType + mordPrefix + mordSno + mordSrl + "' And DelyDate='" + mmDDyyyy(.TextMatrix(i, n)) + "'"))
                        If Val(.TextMatrix(i, n + 1)) <> 0 Then
                            If Val(.TextMatrix(i, n + 2)) > Val(.TextMatrix(i, n + 1)) Then
                                MsgBox "Machine : " + .TextMatrix(i, 1) + " Production Schedule " + CStr(i) + ". Entered Qty is more than available Qty."
                                CheckTotal = False
                                Exit Function
                            End If
                        Else
                            .TextMatrix(i, n + 1) = ""
                            .TextMatrix(i, n + 2) = ""
                        End If
                    Else
                         .TextMatrix(i, n) = ""
                         .TextMatrix(i, n + 1) = ""
                         .TextMatrix(i, n + 2) = ""
                    End If
                End If
                mTotal = mTotal + Val(.TextMatrix(i, n + 2))
                n = n + 3
            Next
            
            .TextMatrix(i, .Cols - 1) = mTotal
            If mTotal > Val(Grid.TextMatrix(i, 3)) Then
                MsgBox "Machine : " + .TextMatrix(i, 1) + " Production Schedule : (" + CStr(i) + "). Entered Total Qty is more than Production Capacity."
                CheckTotal = False
            End If
            
            If mTotal > Val(txtDeliveryDateRM.Tag) Then
                MsgBox "Enter Total Qty. is more than production requirement qty.", vbOKOnly + vbInformation
                CheckTotal = False
            End If
        Next
    End With
End Function

Private Sub cmdTotal_Click()
    CheckTotal
End Sub

Private Sub Form_Activate()
    FrameFooter.Top = Me.Height - FrameFooter.Height - 750
    Grid.Height = FrameFooter.Top - Grid.Top - 500
    Grid.Width = Me.Width - Grid.Left - 500
    GridPurch.Width = Me.Width - GridPurch.Left - 500
    
    optPlant(0).Value = True
    optPlant_Click 0
End Sub

Private Sub ScheduleDetail()
    If txtDeliveryDateRM.Text = "" Then Exit Sub
    If Val(txtDeliveryDateRM.Tag) = 0 Then Exit Sub
    Dim mDeliveryQty As Double
    mDeliveryQty = Val(txtDeliveryDateRM.Tag)
    Dim mLastDate As String
    
    Grid.Rows = 3
    Dim mStore As String, rsMachine As New ADODB.Recordset, mCapacity As Currency
    rsMachine.CursorLocation = adUseClient
    rsMachine.Open "Select Machine=M.Code,Store=I.Store,Qty=HourlyProduction,ProcessName=MStore.Name,Unit=I.Unit " _
        & " From Machines M " _
        & " Inner Join ItemMaster I on I.Code=M.Code" _
        & " Inner Join Stores S on S.Code=I.Store and S.Name like '%" + mPlant + "%'" _
        & " Inner Join ProdMachine P on P.Machine=M.Code and P.Code='" + txtItem.Tag + "'" _
        & " Inner Join Stores MStore on MStore.Code=M.Store and MStore.Branch=M.Branch" _
        & " order by S.Adrl3,M.Code", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsMachine.EOF = False Then
        rsMachine.MoveFirst
        Do While rsMachine.EOF = False
            Grid.AddItem rsMachine!ProcessName + vbTab + rsMachine!Machine + vbTab + CStr(rsMachine!Qty) + vbTab + CStr(rsMachine!Qty * 24) + vbTab + rsMachine!Unit
            rsMachine.MoveNext
        Loop
        cmdSave.Enabled = True
        cmdCancel.Enabled = True
        GridPurch.Enabled = False
    End If
    rsMachine.Close
    If Grid.Rows = 3 Then Grid.Rows = 4
    Grid.FixedRows = 3
    Dim rsPrd As New ADODB.Recordset
    
    mEntryMode = ""
    'Check Edit Mode
    If FindValue("Select IsNull(QtyEqsn,'') from Production where QtyEqsn='" + mordYearCode + mordType + mordPrefix + mordSno + mordSrl + "' and Branch='" + gBranch + "'") = mordYearCode + mordType + mordPrefix + mordSno + mordSrl Then
        'Fill already exist date -- edit mode
        Dim x As Integer
        mEntryMode = "E"
        For i = Grid.FixedRows To Grid.Rows - 1
            mStore = FindValue("Select IsNull(Code,'') from Stores where Name='" + Grid.TextMatrix(i, 0) + "' And Branch='" + gBranch + "'")
            rsPrd.CursorLocation = adUseClient
            rsPrd.Open "Select DelyDate,Sum(Qty) as Qty From Production" _
                & " Where QtyEqsn='" + mordYearCode + mordType + mordPrefix + mordSno + mordSrl + "'" _
                & " And Machine='" + Grid.TextMatrix(i, 1) + "'" _
                & " And Store='" + mStore + "'" _
                & " Group By DelyDate" _
                & " order by DelyDate", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
            
            If rsPrd.EOF = False Then
                n = 7  'Changed n = 4
                rsPrd.MoveFirst
                Do While rsPrd.EOF = False
                    If n < Grid.Cols - 2 Then
                        Grid.TextMatrix(i, n) = rsPrd!DelyDate
                        Grid.TextMatrix(i, n + 1) = rsPrd!Qty
                        Grid.TextMatrix(i, n + 2) = rsPrd!Qty
                    End If
                    rsPrd.MoveNext
                    n = n + 3
                Loop
            End If
            rsPrd.Close
        Next
    Else
        'Fill Schedule detail as new record
        Dim mCountCol As Integer, mCountQty As Double, mCountFillQty As Double
        For i = Grid.FixedRows To Grid.Rows - 1
            mCountFillQty = 0
            mLastDate = ""
            mStore = FindValue("Select IsNull(Code,'') from Stores where Name='" + Grid.TextMatrix(i, 0) + "' And Branch='" + gBranch + "'")
            mCountQty = mDeliveryQty
            mCapacity = Val(Grid.TextMatrix(i, 3))
            
            'Find Record in Production Table
            OpenRsView rsPrd, "Production", "QtyEqsn<>'" + mordYearCode + mordType + mordPrefix + mordSno + mordSrl + "' and Machine='" + Grid.TextMatrix(i, 1) + "' and Store='" + mStore + "' And DocDate>'" + mmDDyyyy(txtDeliveryDateRM.Text) + "' Group by DocDate order by DocDate ", , "Sum(Qty) as Qty"
            If rsPrd.EOF = False Then
                mCountCol = 7   'Changed mCountCol = 4
                rsPrd.MoveFirst
                Do While rsPrd.EOF = False
                    If mCountCol > 0 Then
                        If rsPrd!Qty < Val(Grid.TextMatrix(i, 3)) Then
                            If mCountQty > rsPrd!Qty Then
                                Grid.TextMatrix(i, mCountCol + 1) = rsPrd!Qty
                                mCountQty = mCountCol - rsPrd!Qty
                            Else
                                Grid.TextMatrix(i, mCountCol + 1) = mCountQty
                                mCountQty = 0
                            End If
                            mCountFillQty = mCountFillQty + Val(Grid.TextMatrix(i, mCountCol + 1))
                        End If
                        Grid.TextMatrix(i, mCountCol) = rsPrd!DocDate
                        mLastDate = rsPrd!DocDate
                    End If
                    rsPrd.MoveNext
                    mCountCol = mCountCol + 3
                Loop
            End If
            rsPrd.Close
            
            'Fill Pending Availabel qty. where Available qty. field is blank in grid
            If mCountFillQty < Val(Grid.TextMatrix(i, 3)) Then
                If mLastDate = "" Then mLastDate = txtDeliveryDateRM.Text
                mCountCol = 7  'Changed mCountCol = 4
                For n = 1 To 10
                    If mCountQty > 0 Then
                        If Val(Grid.TextMatrix(i, mCountCol + 1)) = 0 Then
                            If mCountQty > Val(Grid.TextMatrix(i, 3)) Then
                                Grid.TextMatrix(i, mCountCol + 1) = Val(Grid.TextMatrix(i, 3))
                                mCountQty = mCountQty - Val(Grid.TextMatrix(i, 3))
                            Else
                                Grid.TextMatrix(i, mCountCol + 1) = mCountQty
                                mCountQty = 0
                            End If
                            mLastDate = DateAdd("d", 1, DDmmyyyy(mLastDate))
                            Grid.TextMatrix(i, mCountCol) = mLastDate
                            If mCountQty <= 0 Then Exit For
                        End If
                    End If
                    mCountCol = mCountCol + 3
                Next
            End If
            
        Next
        
    End If
    
    'Fill Blank Availaible qty. with capacity
    For i = Grid.FixedRows To Grid.Rows - 1
        mCapacity = Val(Grid.TextMatrix(i, 3))
        mLastDate = DateAdd("d", 1, mmDDyyyy(txtDeliveryDateRM.Text))
        mCol = 7   'Changed mCol = 4
        For n = 1 To 10
            If Grid.TextMatrix(i, mCol) <> "" Then
                mLastDate = Grid.TextMatrix(i, mCol)
            Else
                mLastDate = DateAdd("d", 1, mLastDate)
            End If
            
            If Val(Grid.TextMatrix(i, mCol + 1)) < mCapacity Then
                If Grid.TextMatrix(i, mCol) = "" Then Grid.TextMatrix(i, mCol) = DDmmyyyy(mLastDate)
                Grid.TextMatrix(i, mCol + 1) = mCapacity - Val(Grid.TextMatrix(i, mCol + 2))
            End If
            mCol = mCol + 3
        Next
    Next
End Sub

Private Sub Form_Load()
    GridSetting
End Sub

Private Sub Grid_DblClick()
    mRow = Grid.RowSel
    mCol = Grid.ColSel
    If mRow <= (Grid.FixedRows - 1) Or mCol <= (Grid.FixedCols - 1) Then Exit Sub
    Grid.Row = mRow
    Grid.Col = mCol
    txtValue.Move Grid.Left + Grid.CellLeft, Grid.Top + Grid.CellTop, Grid.CellWidth, Grid.CellHeight
    txtValue.Text = Grid.TextMatrix(mRow, mCol)
    txtValue.Visible = True
    txtValue.SetFocus
End Sub

Private Sub Grid_Scroll()
    txtValue.Visible = False
End Sub

Private Sub GridPurch_DblClick()
    Dim x As Integer
    txtDeliveryDateRM.Text = ""
    mRow = GridPurch.RowSel
    txtDeliveryDateRM.Tag = ""
    If IsDate(GridPurch.TextMatrix(GridPurch.RowSel, GridPurch.Cols - 1)) = True Then
        txtDeliveryDateRM.Tag = Val(GridPurch.TextMatrix(GridPurch.RowSel, 5))
        txtDeliveryDateRM.Text = GridPurch.TextMatrix(GridPurch.RowSel, GridPurch.Cols - 1)
        For i = 1 To GridPurch.Rows - 1
            For x = 0 To GridPurch.Cols - 1
                GridPurch.Row = i
                GridPurch.Col = x
                GridPurch.CellBackColor = vbWhite
                If GridPurch.Row = mRow Then GridPurch.CellBackColor = vbGreen
            Next
        Next
    Else
        For i = 1 To GridPurch.Rows - 1
            For x = 0 To GridPurch.Cols - 1
                GridPurch.Row = i
                GridPurch.Col = x
                GridPurch.CellBackColor = vbWhite
            Next
        Next
    End If
End Sub

Private Sub optPlant_Click(Index As Integer)
    mPlant = optPlant(Index).Caption
End Sub

Private Sub GridSetting()
    With Grid
        .FixedRows = 0
        .Rows = 5
        .Cols = 38   'Changed .Cols = 35
        .FixedCols = 7  'Changed .FixedCols = 4
        .TextMatrix(0, 0) = "Process"
        .TextMatrix(0, 1) = "Machine"
        
        .TextMatrix(0, 2) = "Hourly Production Capacity"
        .TextMatrix(1, 2) = "Hourly Production Capacity"
        .TextMatrix(2, 2) = "Hourly Production Capacity"
        
        .TextMatrix(0, 3) = "Per Day Production Capacity"
        .TextMatrix(1, 3) = "Per Day Production Capacity"
        .TextMatrix(2, 3) = "Per Day Production Capacity"
        
        'Add
        .TextMatrix(0, 4) = "Production in Unit"
        .TextMatrix(1, 4) = "Production in Unit"
        .TextMatrix(2, 4) = "Production in Unit"
        
        mCol = 7  'Changed mCol = 4
        For i = 1 To 10
            .TextMatrix(0, mCol) = "Production Schedule (" + CStr(i) + ")"
            .TextMatrix(0, mCol + 1) = "Production Schedule (" + CStr(i) + ")"
            .TextMatrix(0, mCol + 2) = "Production Schedule (" + CStr(i) + ")"
            
            .TextMatrix(1, mCol) = "Date"
            .TextMatrix(1, mCol + 1) = "Available"
            .TextMatrix(1, mCol + 2) = "Plan"
            
            .TextMatrix(2, mCol + 1) = "Qty"
            .TextMatrix(2, mCol + 2) = "Qty."
            
            mCol = mCol + 3
        Next
        
        .MergeCol(0) = True
        .MergeCol(1) = True
        .MergeCol(2) = True
        .MergeCol(3) = True
        
        'Add
        .MergeCol(4) = True
        .ColWidth(5) = 0
        .ColWidth(6) = 0
        
        
        .MergeRow(0) = True
        .MergeRow(1) = True
        .MergeRow(2) = True
        .MergeRow(3) = True
        
        
        
        .FixedRows = 3
        
        For i = 0 To .Cols - 1
            .ColAlignment(i) = 6
        Next
        
        .Rows = 4
    End With
End Sub

Private Sub txtValue_Change()
    If Grid.TextMatrix(1, mCol) = "Available" Then
        txtValue.Text = ""
        Exit Sub
    End If
    If Grid.TextMatrix(1, mCol) = "Plan" Then
        If Val(txtValue.Text) > Val(Grid.TextMatrix(mRow, mCol - 1)) Then
            MsgBox "Entered Qty. is more than available qty. Can't Accept", vbOKOnly + vbCritical
            txtValue.Text = ""
            txtQty.SetFocus
            Exit Sub
        End If
        Grid.TextMatrix(mRow, mCol) = Val(txtValue.Text)
    End If
End Sub

Private Sub txtValue_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim mQty As Double, mStore As String
    If KeyCode < 37 Or KeyCode > 40 Then Exit Sub
    
    If Grid.TextMatrix(1, mCol) = "Date" Then
        If IsDate(txtValue.Text) = False Then
            MsgBox "Enter Date is not valid. Can't Accept", vbCritical + vbInformation
            txtValue.Text = ""
            txtValue.SetFocus
            Exit Sub
        End If
        
        If DateValue(txtValue.Text) < DateValue(txtDeliveryDateRM.Text) Then
            MsgBox "Entered date is not accept less than Raw Material Delivery Date", vbOKOnly + vbCritical
            txtValue.Text = ""
            txtValue.SetFocus
            Exit Sub
        End If
    ElseIf Grid.TextMatrix(1, mCol) = "Plan" Then
        UpdateRestQty mCol, mRow
        txtValue.Visible = False
        Exit Sub
    End If
    
    If KeyCode = 37 Then
        If mCol > (Grid.FixedCols - 1) Then mCol = mCol - 1
    ElseIf KeyCode = 38 Then
        If mRow > (Grid.FixedRows - 1) Then mRow = mRow - 1
    ElseIf KeyCode = 39 Then
        If mCol < (Grid.Cols - 1) Then mCol = mCol + 1
    ElseIf KeyCode = 40 Then
        If mRow < (Grid.Rows - 1) Then mRow = mRow + 1
    End If
    txtValue.Visible = False
    Grid.RowSel = mRow
    Grid.ColSel = mCol
    Grid_DblClick
End Sub

Private Sub ScheduleDetail123()
    If txtDeliveryDateRM.Text = "" Then Exit Sub
    If Val(txtDeliveryDateRM.Tag) = 0 Then Exit Sub
    Dim mDeliveryQty As Double
    mDeliveryQty = Val(txtDeliveryDateRM.Tag)

    Grid.Rows = 3
    Dim mStore As String, rsMachine As New ADODB.Recordset
    rsMachine.CursorLocation = adUseClient
    rsMachine.Open "Select Machine=M.Code,Store=I.Store,Qty=HourlyProduction,ProcessName=MStore.Name " _
        & " From Machines M " _
        & " Inner Join ItemMaster I on I.Code=M.Code" _
        & " Inner Join Stores S on S.Code=I.Store and S.Name like '%" + mPlant + "%'" _
        & " Inner Join ProdMachine P on P.Machine=M.Code and P.Code='" + txtItem.Tag + "'" _
        & " Inner Join Stores MStore on MStore.Code=M.Store and MStore.Branch=M.Branch" _
        & " order by S.Adrl3,M.Code", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsMachine.EOF = False Then
        rsMachine.MoveFirst
        Do While rsMachine.EOF = False
            Grid.AddItem rsMachine!ProcessName + vbTab + rsMachine!Machine + vbTab + CStr(rsMachine!Qty) + vbTab + CStr(rsMachine!Qty * 24)
            rsMachine.MoveNext
        Loop
        cmdSave.Enabled = True
        cmdCancel.Enabled = True
        GridPurch.Enabled = False
        
    End If
    rsMachine.Close
    If Grid.Rows = 3 Then Grid.Rows = 4
    Grid.FixedRows = 3
    Dim rsPrd As New ADODB.Recordset
    
    mEntryMode = ""
    'Check Edit Mode
    If FindValue("Select IsNull(QtyEqsn,'') from Production where QtyEqsn='" + mordYearCode + mordType + mordPrefix + mordSno + mordSrl + "' and Branch='" + gBranch + "'") = mordYearCode + mordType + mordPrefix + mordSno + mordSrl Then
        'Fill already exist date -- edit mode
        Dim x As Integer
        mEntryMode = "E"
        For i = Grid.FixedRows To Grid.Rows - 1
            mStore = FindValue("Select IsNull(Code,'') from Stores where Name='" + Grid.TextMatrix(i, 0) + "' And Branch='" + gBranch + "'")
            rsPrd.CursorLocation = adUseClient
            rsPrd.Open "Select DelyDate,Sum(Qty) as Qty From Production" _
                & " Where QtyEqsn='" + mordYearCode + mordType + mordPrefix + mordSno + mordSrl + "'" _
                & " And Machine='" + Grid.TextMatrix(i, 1) + "'" _
                & " And Store='" + mStore + "'" _
                & " Group By DelyDate" _
                & " order by DelyDate", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
            
            If rsPrd.EOF = False Then
                n = 4
                rsPrd.MoveFirst
                Do While rsPrd.EOF = False
                    If n < Grid.Cols - 2 Then
                        Grid.TextMatrix(i, n) = rsPrd!DelyDate
                        Grid.TextMatrix(i, n + 1) = rsPrd!Qty
                        Grid.TextMatrix(i, n + 2) = rsPrd!Qty
                    End If
                    rsPrd.MoveNext
                    n = n + 3
                Loop
            End If
            rsPrd.Close
        Next
    Else
        'Fill Schedule detail as new record
        Dim mLastDate As String, mCountCol As Integer, mCountQty As Double, mCountFillQty As Double
        For i = Grid.FixedRows To Grid.Rows - 1
            mCountFillQty = 0
            mLastDate = ""
            mStore = FindValue("Select IsNull(Code,'') from Stores where Name='" + Grid.TextMatrix(i, 0) + "' And Branch='" + gBranch + "'")
            mCountQty = mDeliveryQty
            
            'Find Record in Production Table
            OpenRsView rsPrd, "Production", "QtyEqsn<>'" + mordYearCode + mordType + mordPrefix + mordSno + mordSrl + "' and Machine='" + Grid.TextMatrix(i, 1) + "' and Store='" + mStore + "' And DocDate>'" + mmDDyyyy(txtDeliveryDateRM.Text) + "' Group by DocDate order by DocDate ", , "Sum(Qty) as Qty"
            If rsPrd.EOF = False Then
                mCountCol = 4
                rsPrd.MoveFirst
                Do While rsPrd.EOF = False
                    If mCountCol > 0 Then
                        If rsPrd!Qty < Val(Grid.TextMatrix(i, 3)) Then
                            If mCountQty > rsPrd!Qty Then
                                Grid.TextMatrix(i, mCountCol + 1) = rsPrd!Qty
                                mCountQty = mCountCol - rsPrd!Qty
                            Else
                                Grid.TextMatrix(i, mCountCol + 1) = mCountQty
                                mCountQty = 0
                            End If
                            mCountFillQty = mCountFillQty + Val(Grid.TextMatrix(i, mCountCol + 1))
                        End If
                        Grid.TextMatrix(i, mCountCol) = rsPrd!DocDate
                        mLastDate = rsPrd!DocDate
                    End If
                    rsPrd.MoveNext
                    mCountCol = mCountCol + 3
                Loop
            End If
            rsPrd.Close
            
            'Fill Pending Availabel qty. where Available qty. field is blank in grid
            If mCountFillQty < Val(Grid.TextMatrix(i, 3)) Then
                If mLastDate = "" Then mLastDate = txtDeliveryDateRM.Text
                mCountCol = 4
                For n = 1 To 10
                    If mCountQty > 0 Then
                        If Val(Grid.TextMatrix(i, mCountCol + 1)) = 0 Then
                            If mCountQty > Val(Grid.TextMatrix(i, 3)) Then
                                Grid.TextMatrix(i, mCountCol + 1) = Val(Grid.TextMatrix(i, 3))
                                mCountQty = mCountQty - Val(Grid.TextMatrix(i, 3))
                            Else
                                Grid.TextMatrix(i, mCountCol + 1) = mCountQty
                                mCountQty = 0
                            End If
                            mLastDate = DateAdd("d", 1, DDmmyyyy(mLastDate))
                            Grid.TextMatrix(i, mCountCol) = mLastDate
                            If mCountQty <= 0 Then Exit For
                        End If
                    End If
                    mCountCol = mCountCol + 3
                Next
            End If
        Next
        
    End If
End Sub

Private Sub UpdateRestQty(mRunCol As Integer, mRunRow As Integer)
    Dim mQty As Currency
    mRunCol = mRunCol - 3
    mQty = Val(txtDeliveryDateRM.Tag)
    Dim x As Integer, xCol As Integer
    mQty = Val(txtDeliveryDateRM.Tag)
    n = 7  'Changed n = 4
    For x = 1 To 10
        If Val(Grid.TextMatrix(mRunRow, n + 2)) = 0 Then
            If mQty <> 0 Then
                If Val(Grid.TextMatrix(mRunRow, n + 1)) > mQty Then
                    Grid.TextMatrix(mRunRow, n + 2) = mQty
                    mQty = 0
                    Exit For
                ElseIf Val(Grid.TextMatrix(mRunRow, n + 1)) <> 0 And Val(Grid.TextMatrix(mRunRow, n + 1)) < mQty Then
                    Grid.TextMatrix(mRunRow, n + 2) = Grid.TextMatrix(mRunRow, n + 1)
                    mQty = mQty - Val(Grid.TextMatrix(mRunRow, n + 1))
                End If
            End If
        Else
            mQty = mQty - Val(Grid.TextMatrix(mRunRow, n + 2))
        End If
        n = n + 3
    Next
End Sub
