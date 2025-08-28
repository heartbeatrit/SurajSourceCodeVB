VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmpickdata 
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5160
   ClientLeft      =   615
   ClientTop       =   420
   ClientWidth     =   9975
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   5160
   ScaleWidth      =   9975
   Begin VB.CommandButton cmdcancel 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Cancel"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   8760
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   4560
      Width           =   1095
   End
   Begin VB.CommandButton cmdaccept 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Accept"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   7680
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   4560
      Width           =   1095
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid griddata 
      Height          =   3975
      Left            =   0
      TabIndex        =   3
      Top             =   480
      Width           =   9975
      _ExtentX        =   17595
      _ExtentY        =   7011
      _Version        =   393216
      BackColor       =   16777215
      FixedCols       =   0
      RowHeightMin    =   400
      BackColorFixed  =   8454143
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
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Label lblheading 
      BackStyle       =   0  'Transparent
      Caption         =   "Pick Data"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   12
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   6615
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00C0FFFF&
      BackStyle       =   1  'Opaque
      Height          =   495
      Left            =   0
      Top             =   0
      Width           =   9975
   End
End
Attribute VB_Name = "frmpickdata"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Public mFormOpen As String
    Public mlinkdocno As String
    Public mpartycode As String
    Public mrepcode As String
    Public mrepstr As String
    Public mPickType As String
Private Sub cmdaccept_Click()
        Dim i As Integer
        mlinkdocno = ""
        If mPickType = "" Then
        For i = 1 To griddata.Rows - 1
            griddata.Row = i
            griddata.Col = 1
            If mPickType = "" Then
                If griddata.CellBackColor = vbGreen Then
                   mlinkdocno = mlinkdocno + "'" + griddata.TextMatrix(i, 1) + "',"
                End If
            Else
            End If
        Next
        Else
             i = griddata.RowSel
              mlinkdocno = griddata.TextMatrix(i, 1)
        End If
        
        If mPickType = "" Then
            If mlinkdocno <> "" Then
               mlinkdocno = Mid(mlinkdocno, 1, Len(mlinkdocno) - 1)
               If mFormOpen = "frmpurchase" Then
                  frmpurchase.PickData
               Else
                    frmpurchase.TxtAdvLicNo.text = mlinkdocno
               End If
            End If
        Else
            frmpurchase.TxtAdvLicNo.text = mlinkdocno
        End If
        Unload frmpickdata
        frmpurchase.cmbparty.Enabled = False
        frmpurchase.cmbexciseper.Enabled = False
End Sub
Private Sub cmdcancel_Click()
        Unload frmpickdata
End Sub

Private Sub Form_Load()
        formcenter Me
        If mPickType = "" Then
            Call griddataentrysetting(mrepcode, mrepstr, griddata)
        Else
            Dim mRs As New ADODB.Recordset
            mRs.Open mrepstr, CnnDatabase, adOpenKeyset, adLockReadOnly
            If mRs.EOF <> True Then
                Set griddata.DataSource = mRs
            End If
            mRs.Close
        End If
End Sub
Private Sub griddata_DblClick()
    If mPickType = "" Then
        Call gridrowcolorgreen(griddata, griddata.RowSel)
    Else
        cmdaccept_Click
    End If
End Sub

