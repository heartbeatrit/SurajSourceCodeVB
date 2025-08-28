VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmProductInfo 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7050
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   11475
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7050
   ScaleWidth      =   11475
   StartUpPosition =   3  'Windows Default
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   5535
      Left            =   240
      TabIndex        =   1
      Top             =   600
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   9763
      _Version        =   393216
      FixedCols       =   0
      RowHeightMin    =   400
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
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
   Begin XButtons.XButton cmdDiscard 
      Height          =   465
      Left            =   10005
      TabIndex        =   0
      Top             =   6480
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Exit"
      Picture         =   "FrmProductInfo.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2363258
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Product Information"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   240
      TabIndex        =   2
      Top             =   120
      Width           =   5295
   End
   Begin VB.Line Line1 
      X1              =   -240
      X2              =   11520
      Y1              =   6360
      Y2              =   6360
   End
End
Attribute VB_Name = "FrmProductInfo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub cmddiscard_Click()
    Unload Me
End Sub
Private Sub Form_Activate()
    Dim mCode As String
    mCode = FindValue("Select IsNull(Code,'') From WorkOrder where YearCode+Type+Prefix+Srl='" + Me.Tag + "'")
    If mCode = "" Then Exit Sub
    
    Dim rsData As New ADODB.Recordset
    OpenRsView rsData, "Addons", "SubType='@P' And Branch='" + gBranch + "' Order by Fld", , "Fld,Head,'' as Value"
    If rsData.EOF = False Then
        Grid.Rows = 1: Grid.Rows = 2: Grid.FixedRows = 1
        Set Grid.DataSource = rsData
        Grid.ColWidth(0) = 500
        Grid.ColWidth(1) = 3000
        Grid.ColWidth(2) = 7000
        Dim rsItem As New ADODB.Recordset
        OpenRsView rsItem, "Addon@P", "Code='" + mCode + "' And Branch='" + gBranch + "'"
        
        If rsItem.EOF = False Then
            Dim i As Integer, n As Integer
            For i = Grid.FixedRows To Grid.Rows - 1
                For n = 0 To rsItem.Fields.Count - 1
                    If Grid.TextMatrix(i, 0) = rsItem.Fields(n).Name Then
                        Grid.TextMatrix(i, 2) = rsItem.Fields(n).Value
                    End If
                Next
            Next
        End If
        rsItem.Close
    End If
    rsData.Close
End Sub
Private Sub Form_Load()
    CenterMe Me
End Sub
