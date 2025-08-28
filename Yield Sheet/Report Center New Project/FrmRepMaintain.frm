VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Begin VB.Form FrmRepMaintain 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   8655
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   13125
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
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8655
   ScaleWidth      =   13125
   Begin VB.Frame FrameUser 
      BackColor       =   &H00FFFFFF&
      Caption         =   "User Right"
      Height          =   6495
      Left            =   4320
      TabIndex        =   40
      Top             =   600
      Visible         =   0   'False
      Width           =   4095
      Begin VB.ListBox listUser 
         Appearance      =   0  'Flat
         Height          =   4080
         Left            =   360
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   41
         Top             =   600
         Width           =   3255
      End
      Begin ReportCenter.xpcmdbutton cmdUserAccept 
         Height          =   735
         Left            =   480
         TabIndex        =   42
         Top             =   5520
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1296
         Caption         =   "Accept"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin ReportCenter.xpcmdbutton cmdUserCancel 
         Height          =   735
         Left            =   2040
         TabIndex        =   43
         Top             =   5520
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1296
         Caption         =   "Cance"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
   End
   Begin VB.Frame FramePreview 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Preivew File"
      Height          =   6855
      Left            =   3480
      TabIndex        =   32
      Top             =   480
      Visible         =   0   'False
      Width           =   6495
      Begin ReportCenter.xpcmdbutton cmdDiscard 
         Height          =   735
         Left            =   3360
         TabIndex        =   37
         Top             =   5880
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1296
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.FileListBox FileName 
         Height          =   330
         Left            =   5520
         Pattern         =   "*.JPG"
         TabIndex        =   34
         Top             =   480
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.ComboBox cmbFile 
         Height          =   360
         Left            =   1680
         TabIndex        =   33
         Top             =   480
         Width           =   3735
      End
      Begin ReportCenter.xpcmdbutton cmdAccept 
         Height          =   735
         Left            =   1800
         TabIndex        =   36
         Top             =   5880
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   1296
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Image ImageFile 
         Height          =   4455
         Left            =   240
         Stretch         =   -1  'True
         Top             =   1080
         Width           =   6015
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Preview File"
         Height          =   495
         Left            =   240
         TabIndex        =   35
         Top             =   480
         Width           =   1455
      End
   End
   Begin ReportCenter.xpcmdbutton cmdSaveAs 
      Height          =   735
      Left            =   8760
      TabIndex        =   30
      Top             =   7680
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   1296
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin ReportCenter.xpcmdbutton cmdGridShow 
      Height          =   735
      Left            =   4920
      TabIndex        =   29
      Top             =   7680
      Width           =   2175
      _ExtentX        =   3836
      _ExtentY        =   1296
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin ReportCenter.xpcmdbutton cmdPreviewFile 
      Height          =   735
      Left            =   1680
      TabIndex        =   27
      Top             =   7680
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   1296
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.TextBox txtSubCodeof 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   9720
      MaxLength       =   29
      TabIndex        =   26
      Text            =   "Text1"
      Top             =   240
      Width           =   3135
   End
   Begin VB.Frame FrameDesign 
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   6615
      Left            =   240
      TabIndex        =   4
      Top             =   840
      Visible         =   0   'False
      Width           =   12615
      Begin VB.CheckBox chkCalculatedCol 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Hide Parameter Heading"
         Height          =   255
         Left            =   7320
         TabIndex        =   38
         Top             =   5160
         Width           =   2895
      End
      Begin VB.TextBox txtValue 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   3000
         TabIndex        =   24
         Top             =   5280
         Width           =   735
      End
      Begin VB.TextBox txtSubTotalon 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   11400
         TabIndex        =   21
         Text            =   "Text3"
         Top             =   4680
         Width           =   855
      End
      Begin VB.TextBox txtSortedon 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   11400
         TabIndex        =   20
         Text            =   "Text3"
         Top             =   4200
         Width           =   855
      End
      Begin VB.TextBox txtColWidth 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   8880
         TabIndex        =   19
         Text            =   "Text3"
         Top             =   4680
         Width           =   855
      End
      Begin VB.TextBox txtMinHeight 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   8880
         TabIndex        =   18
         Text            =   "Text3"
         Top             =   4200
         Width           =   855
      End
      Begin VB.TextBox Text2 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   4320
         TabIndex        =   17
         Text            =   "Text1"
         Top             =   4680
         Width           =   2535
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridPreview 
         Height          =   855
         Left            =   120
         TabIndex        =   16
         Top             =   5640
         Width           =   12255
         _ExtentX        =   21616
         _ExtentY        =   1508
         _Version        =   393216
         FixedCols       =   0
         RowHeightMin    =   400
         BackColorFixed  =   14737632
         BackColorBkg    =   16777215
         MergeCells      =   1
         AllowUserResizing=   3
         Appearance      =   0
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin VB.TextBox txtFormatHeading 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   4320
         MaxLength       =   100
         TabIndex        =   15
         Text            =   "Text1"
         Top             =   4200
         Width           =   2535
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
         Height          =   4095
         Left            =   0
         TabIndex        =   5
         Top             =   0
         Width           =   12615
         _ExtentX        =   22251
         _ExtentY        =   7223
         _Version        =   393216
         Cols            =   13
         RowHeightMin    =   400
         BackColorFixed  =   14737632
         BackColorBkg    =   16777215
         WordWrap        =   -1  'True
         AllowUserResizing=   3
         Appearance      =   0
         FormatString    =   $"FrmRepMaintain.frx":0000
         _NumberOfBands  =   1
         _Band(0).Cols   =   13
      End
      Begin MSForms.CommandButton cmdDown 
         Height          =   495
         Left            =   1920
         TabIndex        =   23
         Top             =   4920
         Width           =   615
         VariousPropertyBits=   19
         Caption         =   "Dw"
         Size            =   "1085;873"
         FontName        =   "Tahoma"
         FontHeight      =   195
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
      End
      Begin MSForms.CommandButton cmdUP 
         Height          =   495
         Left            =   1320
         TabIndex        =   22
         Top             =   4920
         Width           =   615
         VariousPropertyBits=   19
         Caption         =   "Up"
         Size            =   "1085;873"
         FontName        =   "Tahoma"
         FontHeight      =   195
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
      End
      Begin VB.Shape Shape1 
         BackColor       =   &H00E0E0E0&
         Height          =   6255
         Left            =   0
         Top             =   360
         Width           =   12615
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Heading Height"
         Height          =   375
         Index           =   2
         Left            =   7320
         TabIndex        =   14
         Top             =   4680
         Width           =   1335
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Row Height"
         Height          =   375
         Index           =   2
         Left            =   7320
         TabIndex        =   13
         Top             =   4200
         Width           =   1335
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "SubTotal on"
         Height          =   375
         Index           =   1
         Left            =   10080
         TabIndex        =   12
         Top             =   4680
         Width           =   1335
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Sorted on"
         Height          =   375
         Index           =   1
         Left            =   10080
         TabIndex        =   11
         Top             =   4200
         Width           =   1335
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Filter Condition"
         Height          =   375
         Index           =   0
         Left            =   2880
         TabIndex        =   10
         Top             =   4680
         Width           =   2055
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Report Heading"
         Height          =   375
         Index           =   0
         Left            =   2880
         TabIndex        =   9
         Top             =   4200
         Width           =   1935
      End
      Begin MSForms.CommandButton cmdDeleteCol 
         Height          =   495
         Left            =   120
         TabIndex        =   8
         Top             =   4920
         Width           =   1215
         VariousPropertyBits=   19
         Caption         =   "Delete Col."
         Size            =   "2143;873"
         FontName        =   "Tahoma"
         FontHeight      =   195
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
      End
      Begin MSForms.CommandButton cmdInsertCol 
         Height          =   495
         Left            =   1320
         TabIndex        =   7
         Top             =   4440
         Width           =   1215
         VariousPropertyBits=   19
         Caption         =   "Insert Col."
         Size            =   "2143;873"
         FontName        =   "Tahoma"
         FontHeight      =   195
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
      End
      Begin MSForms.CommandButton cmdAddCol 
         Height          =   495
         Left            =   120
         TabIndex        =   6
         Top             =   4440
         Width           =   1215
         VariousPropertyBits=   19
         Caption         =   "Add Col."
         Size            =   "2143;873"
         FontName        =   "Tahoma"
         FontHeight      =   195
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
      End
   End
   Begin VB.ComboBox cmbRep 
      Height          =   360
      Left            =   1680
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   240
      Width           =   4815
   End
   Begin VB.TextBox txtQuery 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6375
      Left            =   1680
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   1
      Top             =   960
      Width           =   10815
   End
   Begin ReportCenter.xpcmdbutton cmdSave 
      Height          =   735
      Left            =   3360
      TabIndex        =   28
      Top             =   7680
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   1296
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin ReportCenter.xpcmdbutton cmdExit 
      Height          =   735
      Left            =   10080
      TabIndex        =   31
      Top             =   7680
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   1296
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin ReportCenter.xpcmdbutton cmdUser 
      Height          =   735
      Left            =   7200
      TabIndex        =   39
      Top             =   7680
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   1296
      Caption         =   "User"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Image ImageBar 
      Height          =   135
      Left            =   0
      Picture         =   "FrmRepMaintain.frx":00AA
      Stretch         =   -1  'True
      Top             =   0
      Width           =   18975
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Group Name"
      Height          =   255
      Left            =   8040
      TabIndex        =   25
      Top             =   240
      Width           =   1695
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Report Code"
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   240
      Width           =   1455
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Report Query"
      Height          =   495
      Left            =   240
      TabIndex        =   0
      Top             =   960
      Width           =   2655
   End
End
Attribute VB_Name = "FrmRepMaintain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim mRow As Integer, mCol As Integer, mUser As String

Private Sub cmbFile_Click()
    If Dir(App.Path + "\Report Preview\" + cmbFile.Text) <> "" Then
        Set ImageFile.Picture = LoadPicture(App.Path + "\Report Preview\" + cmbFile.Text)
    End If
End Sub

Private Sub cmbRep_Click()
    'Sr.|Col.Heading|Group Heading|DataBase Field|Condition|Data Type| Decimal | Visible | Alignment | Total | Graph Col.
    '0     1            2             3               4          5
    ' Decimal | Visible | Alignment | Total | Graph Col.
    '    6          7         8         9        10
    Grid.Rows = 1
    Dim rsRep As New ADODB.Recordset
    OpenRsView rsRep, gDataBaseGenStr + "MyownReports", "Code='" + cmbRep.Text + "'"
    If rsRep.EOF = False Then
        txtQuery.Text = rsRep!UserQuery
        
        Dim mArr() As String, i As Integer, n As Integer
        For i = 0 To listUser.ListCount - 1
            listUser.Selected(i) = False
        Next
        
        FrameUser.Tag = rsRep!Users
        mArr = Split(FrameUser.Tag, "^")
        For i = 0 To UBound(mArr())
            For n = 0 To listUser.ListCount - 1
                listUser.ListIndex = n
                If mArr(i) = listUser.Text Then
                    listUser.Selected(n) = True
                End If
            Next
        Next
        
        Dim rsSearch As New ADODB.Recordset
        OpenRsView rsSearch, gDataBaseGenStr + "TfatSearch", "Code='" + cmbRep.Text + "'", , , "Sno"
        If rsSearch.EOF = False Then
            With rsSearch
                .MoveFirst
                txtColWidth.Text = !ColWidth
                txtFormatHeading = !FormatString
                txtMinHeight.Text = !MinHeight
                txtSortedon.Text = !Sortedon
                txtSubTotalon.Text = !SubTotalon
                txtSubCodeof.Text = !SubCodeof
                cmbFile.Text = !ColHead
                chkCalculatedCol.Value = IIf(!CalculatedCol = True, 1, 0)
                ImageFile.Picture = LoadPicture()
                If cmbFile.Text <> "" Then
                    If Dir(App.Path + "\Report Preview\" + cmbFile.Text) <> "" Then
                        Set ImageFile.Picture = LoadPicture(App.Path + "\Report Preview\" + cmbFile.Text)
                    End If
                End If
                
                .MoveNext
                Do While .EOF = False
                    Grid.Rows = Grid.Rows + 1
                    mRow = Grid.Rows - 1
                    Grid.TextMatrix(mRow, 0) = !Sno
                    Grid.TextMatrix(mRow, 1) = !ColHead
                    Grid.TextMatrix(mRow, 2) = !GroupHead
                    Grid.TextMatrix(mRow, 3) = !ColField
                    Grid.TextMatrix(mRow, 4) = !ColCondition
                    Grid.TextMatrix(mRow, 5) = !ColType
                    Grid.TextMatrix(mRow, 6) = !Decs
                    Grid.TextMatrix(mRow, 7) = IIf(!IsHidden = 0, "No", "Yes")
                    Grid.TextMatrix(mRow, 8) = IIf(!FormatString = "L", "Left", IIf(!FormatString = "R", "Right", "Center"))
                    Grid.TextMatrix(mRow, 9) = IIf(!YesTotal = True, "Yes", "No")
                    Grid.TextMatrix(mRow, 10) = IIf(!GraphCol = True, "Yes", "No")
                    Grid.TextMatrix(mRow, 11) = !ColWidth
                    Grid.TextMatrix(mRow, 12) = IIf(!FitToHeight = True, "Yes", "No")
                    .MoveNext
                Loop
                .Close
            End With
        End If
        GridPreviewSet
    End If
    rsRep.Close
    If Grid.Rows = 1 Then Grid.Rows = 2
    Grid.FixedRows = 1
End Sub

Private Sub cmdAccept_Click()
    FramePreview.Visible = False
End Sub

Private Sub cmdAddCol_Click()
    Grid.Rows = Grid.Rows + 1
    mRow = Grid.Rows - 1
    Dim i As Integer
    Grid.TextMatrix(mRow, i) = mRow
    For i = 1 To Grid.Cols - 1
        Grid.TextMatrix(mRow, i) = Grid.TextMatrix(mRow - 1, i)
    Next
    GridPreviewSet
End Sub

Private Sub cmdDeleteCol_Click()
    Grid.RemoveItem Grid.RowSel
    Dim i  As Integer
    For i = Grid.FixedRows To Grid.Rows - 1
        Grid.TextMatrix(i, 0) = i
    Next
    GridPreviewSet
End Sub

Private Sub cmdDiscard_Click()
    FramePreview.Visible = False
End Sub

Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub cmdGridShow_Click()
    FrameDesign.Visible = IIf(FrameDesign.Visible, False, True)
End Sub

Private Sub cmdPreviewFile_Click()
    FramePreview.Visible = IIf(FramePreview.Visible = True, False, True)
End Sub

Private Sub cmdSave_Click()
    If cmbRep.ListIndex = -1 Then Exit Sub
    
    If Trim(txtSubCodeof.Text) = "" Then
        MsgBox "Group name not entered. Can't Accept", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If Len(cmbRep.Text) > 29 Then
        MsgBox gSal + " Report code length not allow more than 29 character", vbOKOnly + vbInformation
    End If
    
    mUser = ""
    Dim i As Integer
    For i = 0 To listUser.ListCount - 1
        listUser.ListIndex = i
        If listUser.Selected(i) = True Then mUser = mUser + listUser.Text + "^"
    Next
    
    Dim rsRep As New ADODB.Recordset
    
    cnnDataBase.BeginTrans
    
    DeleteData gDataBaseGenStr + "MyownReports", "Code='" + cmbRep.Text + "'"
    DeleteData gDataBaseGenStr + "TfatSearch", "Code='" + cmbRep.Text + "'"
    
    OpenRsAdd rsRep, gDataBaseGenStr + "MyownReports"
    With rsRep
        .AddNew
        NullValueCheck rsRep
        !Code = cmbRep.Text
        !Locked = 0
        !ownReport = 0
        !TouchValue = TouchValueGet
        !UserQuery = txtQuery.Text
        !Users = mUser
        !HWSerial = gHWSerial
        .Update
        .Close
    End With
    
    Dim mTouchValue As Currency
    mTouchValue = TouchValueGet
    
    OpenRsAdd rsRep, gDataBaseGenStr + "TfatSearch"
    With rsRep
        .AddNew
        NullValueCheck rsRep
        !Code = cmbRep.Text
        !ColWidth = Val(txtColWidth.Text)
        !FormatString = txtFormatHeading.Text
        !MinHeight = Val(txtMinHeight.Text)
        !Sortedon = txtSortedon.Text
        !SubTotalon = txtSubTotalon.Text
        !SubCodeof = txtSubCodeof.Text
        !TouchValue = mTouchValue
        !ColHead = cmbFile.Text
        !CalculatedCol = IIf(chkCalculatedCol.Value = 1, 1, 0)
        .Update
        For i = 1 To Grid.Rows - 1
            .AddNew
            NullValueCheck rsRep
            !Code = cmbRep.Text
            !Sno = Val(Grid.TextMatrix(i, 0))
            !ColHead = Grid.TextMatrix(i, 1)
            !GroupHead = Grid.TextMatrix(i, 2)
            !ColField = Grid.TextMatrix(i, 3)
            !ColCondition = Grid.TextMatrix(i, 4)
            !ColType = Grid.TextMatrix(i, 5)
            !Decs = Val(Grid.TextMatrix(i, 6))
            !IsHidden = IIf(Grid.TextMatrix(i, 7) = "Yes", 1, 0)
            !FormatString = Left(Grid.TextMatrix(i, 8), 1)
            !YesTotal = IIf(Grid.TextMatrix(i, 9) = "Yes", 1, 0)
            !GraphCol = IIf(Grid.TextMatrix(i, 10) = "Yes", 1, 0)
            !ColWidth = Val(Grid.TextMatrix(i, 11))
            !FitToHeight = IIf(Grid.TextMatrix(i, 12) = "Yes", 1, 0)
            !TouchValue = mTouchValue
            !Authorise = "A00"
            !AuthIDs = gUser
            !HWSerial = gHWSerial
            !CalculatedCol = IIf(InStr(Grid.TextMatrix(i, 3), "~") <> 0, 1, 0)
            .Update
        Next
        .Close
    End With
    cnnDataBase.CommitTrans
    
    'FrameDesign.Visible = False
    'Grid.Rows = 1: Grid.Rows = 2: Grid.FixedRows = 1
    'txtQuery.Text = ""
    'cmbRep.ListIndex = -1: txtSubCodeof.Text = ""
End Sub

Private Sub cmdSaveAs_Click()
    If cmbRep.ListIndex = -1 Then Exit Sub
    
    Dim mCode As String
    mCode = InputBox("Enter New Report Format Name..", "asfdasdf")
    If mCode = "" Then Exit Sub
    If FindData(gDataBaseGenStr + "MyownReports", "Code", "Code='" + mCode + "'") <> "" Then
        MsgBox gSal + "Entered Report Name is Already Exist...", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If Len(mCode) > 29 Then
        MsgBox gSal + "Entered length is not accept greater than 29 character", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    Dim mTable As String
    mTable = TempFileNameGet
    With cnnDataBase
        .BeginTrans
        .Execute "Select * into " + mTable + " from " + gDataBaseGenStr + "MyownReports where Code='" + cmbRep.Text + "'"
        .Execute "Update " + mTable + " set Code='" + mCode + "'"
        .Execute "Insert into " + gDataBaseGenStr + "MyownReports select * from " + mTable
        .Execute "Drop Table " + mTable
        .Execute "Select * into " + mTable + " from " + gDataBaseGenStr + "TfatSearch where Code='" + cmbRep.Text + "'"
        .Execute "Update " + mTable + " set Code='" + mCode + "'"
        .Execute "Insert into " + gDataBaseGenStr + "TfatSearch select * from " + mTable
        .CommitTrans
    End With
    
    ComboAdd cmbRep, "Select Distinct Code from " + gDataBaseGenStr + "MyownReports order by code"
End Sub

Private Sub cmdUser_Click()
    FrameUser.Visible = IIf(FrameUser.Visible = True, False, True)
End Sub

Private Sub cmdUserAccept_Click()
    FrameUser.Visible = False
End Sub

Private Sub cmdUserCancel_Click()
    FrameUser.Visible = False
End Sub

Private Sub Form_Load()
    FormSetup Me
    ComboAdd cmbRep, "Select Distinct Code from " + gDataBaseGenStr + "MyownReports order by code"
    SetImage
    
    ListAdd listUser, "Select Distinct Ids from " + gDataBaseGenStr + "TfatPass order by Ids"
    
    'On Error Resume Next
    'MkDir App.Path + "\Report Preview"
   '
   ' FileName.Path = App.Path + "\Report Preview"
   ' Dim i As Integer
   ' If FileName.ListCount > 0 Then
   '     For i = 0 To FileName.ListCount - 1
   '         FileName.ListIndex = i
   '         cmbFile.AddItem FileName.FileName
   '     Next
   ' End If
End Sub

Private Sub Grid_Click()
    mCol = Grid.ColSel
    mRow = Grid.RowSel
    'Sr.|Col. Heading|Group Heading|DataBase Field Name| Condition|Data Type|
    ' 0        1             2          3                    4       5
    'Decimal | Hide | Alignment | Total | Graph Col.|Width    | Fit In Height
    '   6        7       8          9          10       11           12
    txtValue.Visible = False
    If InStr("1 2 3 4 6", Trim(CStr(mCol))) <> 0 Then
        Grid.Row = mRow
        Grid.Col = mCol
        txtValue.Move Grid.Left + Grid.CellLeft, Grid.Top + Grid.CellTop, Grid.CellWidth, Grid.CellHeight
        txtValue.Text = Grid.TextMatrix(mRow, mCol)
        txtValue.Visible = True
        txtValue.SetFocus
    ElseIf mCol = 5 Then  'DataType
        If UCase(Grid.TextMatrix(mRow, mCol)) = "STR" Then
            Grid.TextMatrix(mRow, mCol) = "NUM"
        ElseIf UCase(Grid.TextMatrix(mRow, mCol)) = "NUM" Then
            Grid.TextMatrix(mRow, mCol) = "DTE"
        ElseIf UCase(Grid.TextMatrix(mRow, mCol)) = "DTE" Then
            Grid.TextMatrix(mRow, mCol) = "QTY"
        ElseIf UCase(Grid.TextMatrix(mRow, mCol)) = "QTY" Then
            Grid.TextMatrix(mRow, mCol) = "RTE"
        ElseIf UCase(Grid.TextMatrix(mRow, mCol)) = "RTE" Then
            Grid.TextMatrix(mRow, mCol) = "STR"
        Else
            Grid.TextMatrix(mRow, mCol) = "STR"
        End If
    ElseIf InStr("7 9 10 12", Trim(CStr(mCol))) <> 0 Then
        Grid.TextMatrix(mRow, mCol) = IIf(Grid.TextMatrix(mRow, mCol) = "Yes", "No", "Yes")
        If mCol = 7 Then
            If Grid.TextMatrix(mRow, mCol) = "No" Then
                If GridPreview.ColWidth(Grid.RowSel - 1) < 1000 Then
                    GridPreview.ColWidth(Grid.RowSel - 1) = 1000
                End If
            End If
        End If
    ElseIf mCol = 8 Then  'DataType
        If Grid.TextMatrix(mRow, mCol) = "Left" Then
            Grid.TextMatrix(mRow, mCol) = "Right"
        ElseIf Grid.TextMatrix(mRow, mCol) = "Right" Then
            Grid.TextMatrix(mRow, mCol) = "Center"
        ElseIf Grid.TextMatrix(mRow, mCol) = "Center" Then
            Grid.TextMatrix(mRow, mCol) = "Left"
        End If
    End If
End Sub

Private Sub Grid_KeyPress(KeyAscii As Integer)
    If KeyAscii = 32 Then
        Grid.Row = Grid.RowSel
        Grid.Col = Grid.ColSel
        Grid_Click
    End If
End Sub

Private Sub Grid_Scroll()
    txtValue.Visible = False
End Sub

Private Sub GridPreview_Click()
    Dim i As Integer
    For i = 0 To GridPreview.Cols - 1
        Grid.TextMatrix(i + 1, 11) = GridPreview.ColWidth(i)
    Next
End Sub

Private Sub txtValue_Change()
    Grid.TextMatrix(mRow, mCol) = txtValue.Text
End Sub

Private Sub txtValue_KeyDown(KeyCode As Integer, Shift As Integer)
    '1 2 3 4 6
    If InStr("37 38 39 40", CStr(KeyCode)) = 0 Then Exit Sub
    If KeyCode = 37 Then
        If txtValue.SelStart = 0 Then
            If mCol > 1 Then mCol = mCol - 1
        End If
    ElseIf KeyCode = 39 Then
        If txtValue.SelStart = Len(txtValue.Text) Then
            If mCol < 4 Then mCol = mCol + 1
        End If
        'If mCol < 4 Then mCol = mCol + 1
    ElseIf KeyCode = 38 Then
        If mRow > 1 Then mRow = mRow - 1
    ElseIf KeyCode = 40 Then
        If mRow < Grid.Rows - 1 Then mRow = mRow + 1
    End If
    Grid.RowSel = mRow
    Grid.ColSel = mCol
    Grid_Click
End Sub

Private Sub txtValue_KeyPress(KeyAscii As Integer)
    If mCol = 6 Then NumericText KeyAscii, txtValue
End Sub

Private Sub GridPreviewSet()
    GridPreview.Rows = 2: GridPreview.FixedCols = 0
    GridPreview.Cols = Grid.Rows - 1
    Dim i As Integer
    For i = 1 To Grid.Rows - 1
        GridPreview.TextMatrix(0, i - 1) = Grid.TextMatrix(i, 1)
        GridPreview.ColWidth(i - 1) = Val(Grid.TextMatrix(i, 11))
    Next
End Sub

Private Sub SetImage()
    cmdExit.ImageSetup "Exit", "Exit"
    cmdSaveAs.ImageSetup "Save", "Save As"
    cmdSave.ImageSetup "Save", "Save"
    cmdGridShow.ImageSetup "Setup", "Show Grid Design"
    cmdAccept.ImageSetup "Select", "Accept"
    cmdDiscard.ImageSetup "Cancel", "Discard"
End Sub
