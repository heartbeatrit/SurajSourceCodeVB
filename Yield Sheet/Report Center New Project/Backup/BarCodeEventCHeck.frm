VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
Begin VB.Form FrmItemGroup 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5355
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   10920
   ClipControls    =   0   'False
   ControlBox      =   0   'False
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
   MinButton       =   0   'False
   ScaleHeight     =   5355
   ScaleWidth      =   10920
   Begin VB.ComboBox cmbGrp 
      Height          =   360
      Left            =   2160
      Style           =   2  'Dropdown List
      TabIndex        =   12
      Top             =   1440
      Width           =   3855
   End
   Begin VB.FileListBox FileItem 
      Height          =   330
      Left            =   5640
      Pattern         =   "*.JPG"
      TabIndex        =   10
      Top             =   3240
      Visible         =   0   'False
      Width           =   600
   End
   Begin VB.ComboBox cmbPicturePath 
      Height          =   360
      Left            =   2160
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   2160
      Width           =   3855
   End
   Begin VB.Frame FrameList 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5265
      Left            =   6375
      TabIndex        =   2
      Top             =   360
      Width           =   4575
      Begin VB.TextBox txtSearch 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   960
         TabIndex        =   3
         Tag             =   "NN"
         Top             =   4365
         Width           =   3375
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
         Height          =   3135
         Left            =   120
         TabIndex        =   4
         Top             =   960
         Width           =   4455
         _ExtentX        =   7858
         _ExtentY        =   5530
         _Version        =   393216
         BackColor       =   16777215
         FixedCols       =   0
         RowHeightMin    =   500
         BackColorFixed  =   12632256
         BackColorSel    =   16761024
         BackColorBkg    =   16777215
         WordWrap        =   -1  'True
         ScrollTrack     =   -1  'True
         FocusRect       =   0
         AllowUserResizing=   3
         Appearance      =   0
         FormatString    =   "Code   |     Name"
         BandDisplay     =   1
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin ReportCenter.AddEdit AddButton 
         Height          =   615
         Left            =   120
         TabIndex        =   5
         Top             =   120
         Width           =   4335
         _ExtentX        =   7646
         _ExtentY        =   1085
      End
      Begin VB.Line Line1 
         X1              =   4560
         X2              =   4560
         Y1              =   -600
         Y2              =   7920
      End
      Begin VB.Label Label10 
         BackStyle       =   0  'Transparent
         Caption         =   "Search"
         Height          =   375
         Left            =   120
         TabIndex        =   6
         Top             =   4365
         Width           =   975
      End
      Begin VB.Line Line3 
         X1              =   0
         X2              =   0
         Y1              =   -120
         Y2              =   6480
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00404040&
      BorderStyle     =   0  'None
      Caption         =   "Frame2"
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   19095
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "Product Group  Master"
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
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Tag             =   "NN"
         Top             =   80
         Width           =   2535
      End
      Begin VB.Line Line2 
         X1              =   0
         X2              =   13200
         Y1              =   480
         Y2              =   480
      End
      Begin VB.Image ImageBar 
         Height          =   375
         Left            =   0
         Picture         =   "BarCodeEventCHeck.frx":0000
         Stretch         =   -1  'True
         Top             =   0
         Width           =   18975
      End
   End
   Begin VB.TextBox txtName 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   2160
      MaxLength       =   30
      TabIndex        =   0
      Text            =   "Text2"
      Top             =   780
      Width           =   3855
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Sub Group of"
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
      Index           =   1
      Left            =   240
      TabIndex        =   13
      Top             =   1440
      Width           =   1815
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Item Picture"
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
      Left            =   240
      TabIndex        =   11
      Top             =   2160
      Width           =   2055
   End
   Begin VB.Image ImagePhoto 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   2295
      Left            =   2160
      Stretch         =   -1  'True
      Top             =   2760
      Width           =   2655
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Group Name"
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
      Index           =   0
      Left            =   240
      TabIndex        =   7
      Top             =   840
      Width           =   1815
   End
End
Attribute VB_Name = "FrmItemGroup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim mEntryMode As String, mCode As String

Private Sub AddButton_cmdAdd()
    mEntryMode = "Add"
    TextBoxBlank Me
    TextBoxEnable Me, True, True
End Sub

Private Sub AddButton_cmdClose()
    Unload Me
End Sub

Private Sub AddButton_cmdDelete()
    mCode = FindData("ItemMaster", "Code", "Name='" + txtName.Text + "'")
    If Trim(FindData("ItemMaster", "Grp", "Grp='" + mCode + "'")) <> mCode Then
        Dim mAns As Integer
        mAns = MsgBox("Are you sure to delete it?", vbYesNo)
        If mAns = vbYes Then
            cnnDataBase.Execute "Delete from ItemMaster where Code='" + mCode + "' and Flag<>'L'"
        End If
        GridRefresh
    Else
        MsgBox gSal + " Active product group. Can't Delete", vbOKOnly + vbInformation
    End If
End Sub

Private Sub AddButton_cmdEdit()
    mEntryMode = ""
    mCode = FindData("ItemMaster", "Code", "Name='" + txtName.Text + "' and Flag='G'")
    If mCode = "" Then Exit Sub
    TextBoxEnable Me, True
    mEntryMode = "Edit"
End Sub

Private Sub cmdAdd_Click()
    mEntryMode = "Add"
    TextBoxBlank Me
    TextBoxEnable Me, True
End Sub

Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub AddButton_cmdSave()
    If mEntryMode = "" Then
        MsgBox gSal + "Entry mode not found.", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If txtName.Text = "" Then
        MsgBox gSal + "Group Name Not Entered", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If mEntryMode = "Add" Then
        mCode = GetSnoIncrease("", 6, "ItemMaster", "Code", "Flag='G'")
    End If
    
    If mCode = "" Then
        MsgBox gSal + "Product Group Code Not Generate", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If UCase(cmbGrp.Text) = Val(txtName.Text) Then
        MsgBox gSal + "Sub Group & Group Name Should be Seprate", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    cnnDataBase.BeginTrans
    
    Dim rsGrp As New ADODB.Recordset
    DeleteData "ItemMaster", "Code='" + mCode + "' and Flag='G'"
    OpenRsAdd rsGrp, "ItemMaster"
    With rsGrp
        rsGrp.AddNew
        NullValueCheck rsGrp
        !Flag = "G"
        !Code = mCode
        !Name = txtName.Text
        !Grp = FindData("ItemMaster", "Code", "Name='" + cmbGrp.Text + "'")
        !PicturePath = cmbPicturePath.Text
        !TouchValue = TouchValueGet
        !Authorise = "A00"
        !AuthIDs = gUser
        !HWSerial = gHWSerial
        .Update
        .Close
    End With
    
    cnnDataBase.CommitTrans
    
    mEntryMode = ""
    
    TextBoxEnable Me, False
    GridRefresh
End Sub

Private Sub cmbPicturePath_Click()
    On Error Resume Next
    If cmbPicturePath.Text = "" Then
        Set ImagePhoto.Picture = LoadPicture()
    Else
        Set ImagePhoto.Picture = LoadPicture(App.Path + "\ItemPicture\" + cmbPicturePath.Text)
    End If
End Sub

Private Sub Form_Load()
    FormSetup Me, False
    TextBoxBlank Me, ""
    mEntryMode = ""
    
    TextBoxEnable Me, False
    GridRefresh
    FileItem.Path = App.Path + "\ItemPicture\"
    Dim i As Integer
    If FileItem.ListCount <> 0 Then
        For i = 0 To FileItem.ListCount - 1
            FileItem.ListIndex = i
            cmbPicturePath.AddItem FileItem.FileName
        Next
    End If
    ComboAdd cmbGrp, "Select Name from ItemMaster where Flag='G' order by Name"
End Sub

Private Sub Grid_Click()
    Dim mRow As Integer
    mRow = Grid.RowSel
    DataRefresh Grid.TextMatrix(mRow, 1)
End Sub

Private Sub Grid_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode >= 37 And KeyCode <= 40 Then Grid_Click
End Sub

Private Function GridRefresh()
    Dim rsItem As New ADODB.Recordset
    rsItem.CursorLocation = adUseClient
    rsItem.Open "Select Name,Code from ItemMaster where Flag='G' order by Name", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
    If rsItem.EOF = False Then
        Set Grid.DataSource = rsItem
        Grid.ColWidth(0) = Grid.Width - 900
        Grid.ColWidth(1) = 800
        GridLineColor Grid
    Else
        Grid.Rows = 1: Grid.Rows = 2
    End If
    Grid.FixedRows = 1
    rsItem.Close
End Function

Private Function DataRefresh(xCode As String) As Boolean
    DataRefresh = False
    Dim rsItem As New ADODB.Recordset
    OpenRsView rsItem, "ItemMaster", "Code='" + xCode + "' and Flag='G'", "Code,Name,PicturePath,Grp"
    If rsItem.EOF = False Then
        cmbPicturePath.ListIndex = -1
        DataRefresh = True
        mCode = rsItem!Code
        txtName.Text = rsItem!Name
        ComboDataSelect cmbPicturePath, rsItem!PicturePath
        ComboDataSelect cmbGrp, FindData("ItemMaster", "Name", "Code='" + rsItem!Grp + "' and Flag='G'")
    End If
    rsItem.Close
End Function

Private Sub txtSearch_Change()
    Dim mCol As Integer, mRow As Integer, i As Integer
    mCol = Grid.ColSel
    mRow = Grid.RowSel
    For i = Grid.FixedRows To Grid.Rows - 1
        If InStr(UCase(Grid.TextMatrix(i, mCol)), UCase(txtSearch.Text)) <> 0 Then
            Grid.Row = i
            Grid.Col = mCol
            Grid.TopRow = i
            Grid.SetFocus
            Exit For
        End If
    Next
    txtSearch.SetFocus
End Sub


