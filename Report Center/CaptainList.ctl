VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.UserControl CaptainList 
   BackColor       =   &H00FFFFFF&
   ClientHeight    =   8385
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   9150
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ScaleHeight     =   8385
   ScaleWidth      =   9150
   Begin VB.Frame FramePicture 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   13935
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5175
      Begin MSComctlLib.ImageList ImageEmployee 
         Left            =   2280
         Top             =   0
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         MaskColor       =   12632256
         _Version        =   393216
      End
      Begin MSComctlLib.ListView lvEmp 
         Height          =   6495
         Left            =   240
         TabIndex        =   1
         Top             =   600
         Width           =   4815
         _ExtentX        =   8493
         _ExtentY        =   11456
         Arrange         =   2
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         PictureAlignment=   3
         TextBackground  =   -1  'True
         _Version        =   393217
         Icons           =   "ImageEmployee"
         SmallIcons      =   "ImageEmployee"
         ColHdrIcons     =   "ImageEmployee"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   0
      End
      Begin VB.Line Line1 
         X1              =   120
         X2              =   120
         Y1              =   0
         Y2              =   9640
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Captain List"
         ForeColor       =   &H000000C0&
         Height          =   255
         Left            =   240
         TabIndex        =   2
         Top             =   240
         Width           =   1215
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   375
         Left            =   3000
         Stretch         =   -1  'True
         Top             =   0
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Line Line2 
         X1              =   120
         X2              =   10000
         Y1              =   120
         Y2              =   120
      End
   End
End
Attribute VB_Name = "CaptainList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
    Public mCode As String
    Public Event Click()

Public Sub FetchCaptain()
    lvEmp.ListItems.Clear
    
    ImageEmployee.ImageHeight = 60
    ImageEmployee.ImageWidth = 60
    
    Dim mStr As String, i As Integer
    Dim rsEmp As New ADODB.Recordset
    OpenRsView rsEmp, "Salesman", "Category='002' and Hide=0", "Code,Name,Designation"
    If rsEmp.EOF = False Then
        rsEmp.MoveFirst
        Do While rsEmp.EOF = False
            If Trim(rsEmp!Designation) <> "" Then
                If Dir(App.Path + "\Employee Photo\" + Trim(rsEmp!Designation)) <> "" Then
                    Set Image1.Picture = LoadPicture(App.Path + "\Employee Photo\" + rsEmp!Designation)
                    ImageEmployee.ListImages.Add , , Image1.Picture
                    lvEmp.ListItems.Add , , rsEmp!Name, ImageEmployee.ListImages.Count
                    lvEmp.ListItems(lvEmp.ListItems.Count).ToolTipText = rsEmp!Code
                Else
                    lvEmp.ListItems.Add , , rsEmp!Name
                    lvEmp.ListItems(lvEmp.ListItems.Count).ToolTipText = rsEmp!Code
                End If
            Else
                lvEmp.ListItems.Add , , rsEmp!Name
                lvEmp.ListItems(lvEmp.ListItems.Count).ToolTipText = rsEmp!Code
            End If
            rsEmp.MoveNext
        Loop
    End If
    rsEmp.Close
End Sub

Private Sub lvEmp_Click()
    mCode = lvEmp.SelectedItem.ToolTipText
    RaiseEvent Click
End Sub

Public Sub Resize(mHeight As Integer, mWidth As Integer)
    UserControl.Height = mHeight
    UserControl.Width = mWidth
    lvEmp.Height = UserControl.Height - lvEmp.Top - 100
    lvEmp.Width = UserControl.Width - lvEmp.Left - 100
End Sub

