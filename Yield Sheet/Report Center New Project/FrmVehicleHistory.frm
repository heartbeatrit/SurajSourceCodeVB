VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form FrmVehicleHistory 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Vehicle History"
   ClientHeight    =   8745
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   10545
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
   MaxButton       =   0   'False
   ScaleHeight     =   8745
   ScaleWidth      =   10545
   StartUpPosition =   2  'CenterScreen
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   6135
      Left            =   240
      TabIndex        =   13
      Top             =   2160
      Width           =   9975
      _ExtentX        =   17595
      _ExtentY        =   10821
      _Version        =   393216
      Rows            =   0
      FixedRows       =   0
      FixedCols       =   0
      RowHeightMin    =   500
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
      WordWrap        =   -1  'True
      AllowUserResizing=   3
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.CommandButton cmdHistory 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Click Here To View History"
      Height          =   615
      Left            =   6600
      TabIndex        =   12
      Top             =   240
      Width           =   3615
   End
   Begin VB.TextBox txtName 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   1920
      TabIndex        =   11
      Text            =   "Text1"
      Top             =   240
      Width           =   4215
   End
   Begin VB.TextBox txtLocal 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   5760
      TabIndex        =   9
      Text            =   "Text1"
      Top             =   1560
      Width           =   1575
   End
   Begin VB.TextBox txtKey 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   8640
      TabIndex        =   8
      Text            =   "Text1"
      Top             =   1560
      Width           =   1575
   End
   Begin VB.TextBox txtChassis 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   5760
      TabIndex        =   5
      Text            =   "Text1"
      Top             =   1080
      Width           =   1575
   End
   Begin VB.TextBox txtEngine 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   8640
      TabIndex        =   4
      Text            =   "Text1"
      Top             =   1080
      Width           =   1575
   End
   Begin VB.TextBox txtAllotment 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   1920
      TabIndex        =   3
      Text            =   "Text1"
      Top             =   1080
      Width           =   2175
   End
   Begin VB.Label lblCustomer 
      BackStyle       =   0  'Transparent
      Caption         =   "Customer Name"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   375
      Left            =   240
      TabIndex        =   10
      Top             =   240
      Width           =   2055
   End
   Begin VB.Label lblKeyNo 
      BackStyle       =   0  'Transparent
      Caption         =   "Key No."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   375
      Left            =   7560
      TabIndex        =   7
      Top             =   1560
      Width           =   2055
   End
   Begin VB.Label lblLocal 
      BackStyle       =   0  'Transparent
      Caption         =   "Local  No."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   375
      Left            =   4440
      TabIndex        =   6
      Top             =   1560
      Width           =   2055
   End
   Begin VB.Label lblEngine 
      BackStyle       =   0  'Transparent
      Caption         =   "Engine No."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   375
      Left            =   7560
      TabIndex        =   2
      Top             =   1080
      Width           =   1335
   End
   Begin VB.Label lblChassis 
      BackStyle       =   0  'Transparent
      Caption         =   "Chassis No."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   375
      Left            =   4440
      TabIndex        =   1
      Top             =   1080
      Width           =   2055
   End
   Begin VB.Label lblAllotment 
      BackStyle       =   0  'Transparent
      Caption         =   "Allotment No."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   375
      Left            =   240
      TabIndex        =   0
      Top             =   1080
      Width           =   2055
   End
End
Attribute VB_Name = "FrmVehicleHistory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim mAllotmentNo As String, mParty As String

Private Sub cmdHistory_Click()
    Dim mStr As String
    mAllotmentNo = txtAllotment.Text
    mParty = FindData("Master", "Code", "ShortName='" + mAllotmentNo + "'")
    
    
    If mParty = "" Then
        MsgBox gSal + " Customer not found. Can't View", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    'Address Detail
    Dim rsData As New ADODB.Recordset
    OpenRsView rsData, "Address", "Code='" + mParty + "'"
    If rsData.EOF = False Then
        Grid.AddItem "***** Customer Detail *****"
        Grid.AddItem "Customer Name" + vbTab + rsData!Name
        Grid.AddItem "Address" + vbTab + rsData!Adrl1 + " " + rsData!Adrl2 + " " + rsData!Adrl3 + " " + rsData!City + " " + rsData!PIN
        Grid.AddItem "Contact" + vbTab + rsData!Tel1 + " " + rsData!Tel2 + " " + rsData!Mobile
        Grid.AddItem "Email" + vbTab + rsData!Email
        
    End If
    rsData.Close
    
    'Booking Detail
    OpenRsView rsData, "orders", "ordNumber='" + mAllotmentNo + "'"
    If rsData.EOF = False Then
        Grid.AddItem ""
        Grid.AddItem ""
        Grid.AddItem "***** Booking Detail  *****"
        Grid.AddItem "Booking Date " + vbTab + ddmmyyyy(rsData!DocDate)
        Grid.AddItem "Allotment No." + vbTab + rsData!ordNumber
        Grid.AddItem "Broker" + vbTab + FindData("Broker", "Name", "Code='" + rsData!Broker + "'")
        Grid.AddItem "Salesman" + vbTab + FindData("Salesman", "Name", "Code='" + rsData!Salesman + "'")
        
        
        Dim rsLedger As New ADODB.Recordset
        OpenRsView rsLedger, "Ledger", "Code='" + rsData!Code + "' And Credit>0 ", , , " order by Touchvalue"
        If rsLedger.EOF = False Then
            rsLedger.MoveFirst
            
            Grid.AddItem "Booking Amt. " + vbTab + CStr(rsLedger!Debit + rsLedger!Credit)
            Grid.AddItem "Amt. received in " + vbTab + IIf(rsLedger!SubType = "BR", "Bank", "Cash")
            If rsLedger!SubType = "BR" Then
            
            
            
            
            End If
            rsLedger.Close
        End If
        rsLedger.Close
    End If
    rsData.Close
End Sub

Private Sub lblAllotment_Click()
    With FrmFind
        .Tag = "Allotment"
        .Show vbModal
        If .Tag <> "" Then
            txtAllotment.Text = .Tag
        End If
    End With
    Unload FrmFind
End Sub
