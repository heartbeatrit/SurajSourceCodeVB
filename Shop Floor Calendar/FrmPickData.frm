VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmPickData 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Sales order List"
   ClientHeight    =   6735
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   10860
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmPickData.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6735
   ScaleWidth      =   10860
   StartUpPosition =   3  'Windows Default
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   5415
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   10335
      _ExtentX        =   18230
      _ExtentY        =   9551
      _Version        =   393216
      RowHeightMin    =   500
      BackColorBkg    =   16777215
      WordWrap        =   -1  'True
      AllowUserResizing=   2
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
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   9390
      TabIndex        =   1
      Top             =   6000
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmPickData.frx":000C
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   262968
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   8280
      TabIndex        =   2
      Top             =   6000
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmPickData.frx":0566
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   262968
   End
End
Attribute VB_Name = "FrmPickData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancel_Click()
    Me.Tag = ""
    Me.Hide
End Sub

Private Sub cmdSave_Click()
    Me.Tag = ""
    Dim mRow As Integer
    mRow = Grid.RowSel
    If Grid.TextMatrix(mRow, 3) <> "" Then
        Me.Tag = Grid.TextMatrix(mRow, 0) + Grid.TextMatrix(mRow, 1) + Grid.TextMatrix(mRow, 2) + Grid.TextMatrix(mRow, 3) + Grid.TextMatrix(mRow, 4)
    Else
        MsgBox "Data not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    Me.Hide
End Sub

Private Sub Form_Activate()
    Me.Top = (FrmSchedule.Height - Me.Height) / 2
    Me.Left = (FrmSchedule.Width - Me.Width) / 2
End Sub

Private Sub Form_Load()
    Dim rsord As New ADODB.Recordset, mStr As String
    mStr = "Select o.YearCode,o.Type,o.Prefix,o.Srl,o.Sno,Convert(Varchar(10),o.DocDate,103),Convert(Varchar(10),o.DeliveryDate,103),M.Name," _
        & "I.Name as ItemName,'o.d. = '+o.xod+'   Thickness = '+o.xThk as Allocation," _
        & "o.Qty,o.Unit,o.Pending " _
        & " From ordersStk o" _
        & " Inner Join ItemMaster I on I.Code=o.Code " _
        & " Inner Join Master M on M.Code=o.Party " _
        & " Where o.Pending>0 And SubType='os' "
    
    OpenRsView rsord, "", , mStr
    If rsord.EOF = False Then
        Grid.FixedCols = 0
        Set Grid.DataSource = rsord
        With Grid
            .ColWidth(0) = 0  'Yearcode
            .ColWidth(1) = 800  'Type
            .ColWidth(2) = 0  'Prefix
            .ColWidth(3) = 800  'Srl
            .ColWidth(4) = 800  'Sno
            .ColWidth(5) = 1200  'DocDate
            .ColWidth(6) = 1200  'DeliveryDate
            .ColWidth(7) = 3000  'Party Name
            .ColWidth(8) = 3000  'Item Name
        End With
    End If
    rsord.Close
End Sub

Private Sub Grid_Click()
    cmdSave_Click
End Sub
