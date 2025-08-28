VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Object = "{E644C91B-78F7-4D86-8316-181A41A236A9}#1.0#0"; "XPButton.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form FrmUpdateAtten 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   2175
   ClientLeft      =   15
   ClientTop       =   30
   ClientWidth     =   10080
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   2175
   ScaleWidth      =   10080
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   6
      Top             =   1800
      Width           =   10080
      _ExtentX        =   17780
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   1
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   5292
            MinWidth        =   5292
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.PictureBox PicBottom 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   615
      Left            =   120
      ScaleHeight     =   615
      ScaleWidth      =   9255
      TabIndex        =   0
      Top             =   960
      Width           =   9255
      Begin VB.TextBox TxtFilePath 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1320
         TabIndex        =   1
         Top             =   240
         Width           =   4455
      End
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   7995
         TabIndex        =   2
         Top             =   120
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmUpdateAtten.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1379064
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   6840
         TabIndex        =   3
         Top             =   120
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Update"
         Picture         =   "FrmUpdateAtten.frx":07BE
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1379064
      End
      Begin ProjetXPButton.XPButton cmdFileSearch 
         Height          =   285
         Left            =   5760
         TabIndex        =   4
         Top             =   240
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   503
         Caption         =   "Search"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label lblFileSelection 
         BackStyle       =   0  'Transparent
         Caption         =   "Select File"
         BeginProperty Font 
            Name            =   "Trebuchet MS"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   240
         Width           =   1215
      End
   End
   Begin MSComDlg.CommonDialog CDialog 
      Left            =   -840
      Top             =   2400
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridData1 
      Height          =   1215
      Left            =   240
      TabIndex        =   7
      Top             =   9960
      Visible         =   0   'False
      Width           =   14175
      _ExtentX        =   25003
      _ExtentY        =   2143
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   400
      BackColorFixed  =   16744576
      BackColorBkg    =   16777215
      GridColorFixed  =   16777215
      GridLinesFixed  =   1
      AllowUserResizing=   3
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
      _Band(0).TextStyleBand=   0
   End
   Begin XButtons.XButton cmdClose 
      Height          =   525
      Left            =   9480
      TabIndex        =   9
      ToolTipText     =   "Close the Form"
      Top             =   0
      Width           =   525
      _ExtentX        =   926
      _ExtentY        =   926
      ImageLeft       =   5
      Picture         =   "FrmUpdateAtten.frx":0D10
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   461762
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackColor       =   &H00404080&
      BackStyle       =   0  'Transparent
      Caption         =   "Attendance Update From Excel (Daily)"
      BeginProperty Font 
         Name            =   "Candara"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000B&
      Height          =   435
      Left            =   120
      TabIndex        =   8
      Top             =   0
      Width           =   5805
   End
   Begin VB.Image Image1 
      Height          =   855
      Left            =   0
      Picture         =   "FrmUpdateAtten.frx":14CE
      Top             =   0
      Width           =   20400
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   14640
      Y1              =   1680
      Y2              =   1680
   End
End
Attribute VB_Name = "FrmUpdateAtten"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdClose_Click()
'    FrmMain.Toolbar1.Visible = True
    Unload Me
End Sub


Private Sub cmdFileSearch_Click()
    CDialog.DialogTitle = "Select Excel File For Price Update"
    CDialog.Filter = ".xlsx"
    CDialog.DefaultExt = "Microsoft Excel Files(*.xlsx)"
    CDialog.ShowOpen
    A = Right(CDialog.FileName, 4)
    If A <> "xlsx" Then
        MsgBox " Not An Excel File", vbOKOnly
        Exit Sub
    Else
        TxtFilePath.Text = CDialog.FileName
    End If
End Sub

Private Sub cmdSave_Click()
        Dim rsLedger As New ADODB.Recordset
        
        If TxtFilePath.Text = "" Then
            MsgBox "Please select xls file", vbOKOnly + vbInformation
            Exit Sub
        End If
        Dim WorkBook As Object
        Dim wSheet As Object
        Dim oExcel As Object
        Set oExcel = CreateObject("Excel.Application")
        Set WorkBook = oExcel.Workbooks.Open(TxtFilePath.Text)
        Set wSheet = WorkBook.Sheets(1)
        Dim mEmpId As String
        With wSheet
            TxtFilePath.Enabled = False
        For i = 2 To 2000
                If .Cells(i, 1) = "" Then Exit For
                mEmpId = .Cells(i, 1)
                If FindValue("Select Empid from Employee Where Branch = 'HO0000' And Empid = '" + mEmpId + "'") <> "" Then
                    Dim mEmp As String, mAdate As String
                    Dim mIntime As String, mOuttime As String, mTime As String
                    Dim mMondate As String
                    
                    mAdate = Format(.Cells(i, 3), "DD-MMM-YYYY")
                   'mMondate = FindValue("SELECT DATEADD(s,-1,DATEADD(mm, DATEDIFF(m,0,'" & mAdate & "')+1,0))")
                   'mMondate = Format(mMondate, "DD-MMM-YYYY")
                   'Dim mTime As String
                    mTime = .Cells(i, 4).Text
                    mIntime = Replace(CStr(mTime), ".", ":")
                    mTime = .Cells(i, 5).Text
                    mOuttime = Replace(CStr(mTime), ".", ":")
                    'mTime = .Cells(i, 8)
                   
                    StatusBar1.Panels(1).Text = "Updating row number " + CStr(i)
                    Dim mShift As String
                    mEmp = mEmpId
                    'mShift = FindValue("Select Shift from Employee Where Branch = '" + FrmPassWord.gBranch + "' And EmpCompid = '" + mEmp + "'")
                    Dim mSttime As String, mEndtime As String
                    Dim mRIn As String, mROut As String
                    
                    If FindValue("Select Empid From InoutDetails Where Empid = '" + mEmp + "'   And ADate = '" + Format(mAdate, "DD-MMM-YYYY") + "'") = "" Then
                        If mIntime <> "" And mOuttime <> "" Then
                        OpenRsAdd rsLedger, "InoutDetails"
                        With rsLedger
                            .AddNew
                            NullValueCheck rsLedger
                            !Empid = mEmp
                            !ADate = Format(mAdate, "DD-MMM-YYYY")
                            Dim mT As String
                            If mIntime <> "" Then
                                mT = Format(Format(mAdate, "DD-MM-YYYY") + " " + mIntime, "DD-MM-YYYY HH:MM:SS")
                                !InTime = mT
                            End If
                            If mOuttime <> "" Then
                                mT = Format(Format(mAdate, "DD-MM-YYYY") + " " + mOuttime, "DD-MM-YYYY HH:MM:SS")
                                !Outtime = mT
                            End If
                            '!Branch = "HO0000"
                            '!Remarks = "Manual Updated"
                            !TouchValue = Val(Format(Now, "YYYYMMDDHHMM"))
                            !AuthIds = gUser
                            !Rate = CStr(FindValue("Select Employee.RateHour From employee Where Empid = '" + !Empid + "'"))
                            .Update
                            .Close
                        End With
                        End If
                End If
                End If
        Next
        End With
        
        WorkBook.Save
        WorkBook.Close
        MsgBox "Data Saved", vbOKOnly + vbInformation
        Unload Me
      '  FrmMain.Toolbar1.Visible = True
End Sub

Public Function OpenRsAdd(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
    On Error Resume Next
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), Xmain.gsDbDbf, adOpenKeyset, adLockPessimistic, adCmdText
End Function

Public Function NullValueCheck(xdatabase As ADODB.Recordset)
    Dim i As Integer
    For i = 0 To xdatabase.Fields.Count - 1
        'Debug.Print CStr(xdatabase.Fields(i).Type) + "  " + xdatabase.Fields(i).Name
        If (xdatabase.Fields(i).Value = Empty Or IsNull(xdatabase.Fields(i).Value) = True) And InStr(UCase(xdatabase.Fields(i).Name), "KEY") = 0 Then
            If xdatabase.Fields(i).Type = 200 Then  'varchar
                xdatabase.Fields(i) = ""
            ElseIf xdatabase.Fields(i).Type = 6 Then 'money
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 5 Then 'float
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 3 Then 'int
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 135 Then 'datetime
                xdatabase.Fields(i) = "01/01/1900"
            ElseIf xdatabase.Fields(i).Type = 131 Then 'numeric
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 201 Then 'text
                xdatabase.Fields(i) = ""
            ElseIf xdatabase.Fields(i).Type = 11 Then 'bit
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 2 Then 'smallint
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 17 Then 'TinyInt
                xdatabase.Fields(i) = 0
            End If
        End If
        
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL" Then xdatabase.Fields(i).Value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL2" Then xdatabase.Fields(i).Value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "AUTHIDS" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "AUTHORISE" Then xdatabase.Fields(i).Value = "A00"
        If UCase(xdatabase.Fields(i).Name) = "ENTEREDBY" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "BRANCH" Then xdatabase.Fields(i).Value = gBranch
        If UCase(xdatabase.Fields(i).Name) = "TOUCHVALUE" Then xdatabase.Fields(i).Value = TouchValueGet
    Next
End Function
Public Function FindValue(ByVal mSqlStr As String)
    Dim Rs As New ADODB.Recordset
    FindValue = ""
    Rs.CursorLocation = adUseClient
    Rs.Open mSqlStr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.EOF = False Then
        FindValue = Rs.Fields(0)
    End If
    If IsNull(FindValue) = True Then FindValue = ""
    
    Rs.Close
End Function



Private Sub Form_Load()
    Me.Top = 100
 '   Me.Width = 14670

    
End Sub




