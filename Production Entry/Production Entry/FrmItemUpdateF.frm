VERSION 5.00
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmItemUpdateF 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   2010
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   4980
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
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   2010
   ScaleWidth      =   4980
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   3
      Top             =   1635
      Width           =   4980
      _ExtentX        =   8784
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   1
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   5292
            MinWidth        =   5292
         EndProperty
      EndProperty
   End
   Begin XButtons.XButton cmdImport 
      Height          =   585
      Left            =   1080
      TabIndex        =   0
      Tag             =   "8"
      Top             =   720
      Width           =   1260
      _ExtentX        =   2223
      _ExtentY        =   1032
      ForeColor       =   0
      Caption         =   "Import Excel"
      Picture         =   "FrmItemUpdateF.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   5377718
   End
   Begin XButtons.XButton cmdExit 
      Height          =   585
      Left            =   2400
      TabIndex        =   2
      Top             =   720
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   1032
      ForeColor       =   0
      Caption         =   "E&xit"
      Picture         =   "FrmItemUpdateF.frx":04CF
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   5377718
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Flanges Import From  Excel"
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
      TabIndex        =   1
      Top             =   45
      Width           =   5535
   End
   Begin VB.Image ImageBar 
      Height          =   375
      Left            =   0
      Picture         =   "FrmItemUpdateF.frx":0A29
      Stretch         =   -1  'True
      Top             =   0
      Width           =   18975
   End
End
Attribute VB_Name = "FrmItemUpdateF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
    Dim i As Integer, mTempStock As String, mTempPurchase As String, msrl As String, mSno As String
    

Private Sub cmdExit_Click()
    Unload frmmain
    Unload Me
End Sub


Private Function DeleteExcelFile() As Boolean
    DeleteExcelFile = False
    On Error Resume Next
    If Dir(App.Path + "\MenuRate.xls") <> "" Then
        Kill App.Path + "\MenuRate.xls"
    End If
    DeleteExcelFile = True
mError:
    If Err.Number <> 0 Then MsgBox Err.Description
End Function

Private Sub cmdImport_Click()
    'On Error GoTo merror
    If Dir(App.Path + "\Products.xls") = "" Then
        MsgBox "Please check  " + App.Path + "\Products.xls is not present", vbOKOnly + vbInformation
        Exit Sub
    End If
    Dim WorkBook As New Excel.WorkBook, wSheet As New Excel.Worksheet, i As Integer, mMenu As String, mStr As String, mGrp As String, mGrp1 As String
    Set WorkBook = Excel.Workbooks.Open(App.Path + "\Products.xls")
    Set wSheet = WorkBook.Sheets(1)
    Dim mItemCode As String, n As Integer, mSrNo As String, mtype As String, mprefix As String, mRate As Double, mRate2 As Double
    With wSheet
        For i = 2 To 3500
            If .Cells(i, 4) = "" Then Exit For
            StatusBar1.Panels(1).text = "Updating row number " & i & ""
            Dim ms As String
            ms = CStr(.Cells(i, 4)) + " " + CStr(.Cells(i, 5)) + " " + CStr(.Cells(i, 6)) + " " + CStr(.Cells(i, 7)) + " " + CStr(.Cells(i, 10)) + " " + CStr(.Cells(i, 11)) + " " + CStr(.Cells(i, 12))
            
            mItemCode = CStr(FindValue("Select Code From Addon@P  Where F015 ='" + ms + "'"))
            
            If mItemCode = "" Then
                ItemAdd "SSSF", CStr(.Cells(i, 3)), CStr(.Cells(i, 4)), CStr(.Cells(i, 11)), "", ms, CStr(.Cells(i, 5)), CStr(wSheet.Cells(i, 10)), CStr(wSheet.Cells(i, 6)), CStr(wSheet.Cells(i, 7)), CStr(wSheet.Cells(i, 9)), CStr(wSheet.Cells(i, 8)), Val(.Cells(i, 12)), .Cells(i, 13)
                'mItemCode = CStr(FindValue("Select Code From Addon@P Where F015 ='" + mS + "'"))
            End If
       Next
     End With
    WorkBook.Save
    WorkBook.Close
    MsgBox "Data Updated successfully", vbOKOnly + vbInformation
    Unload frmmain
    Unload FrmItemUpdate
    'Unload Me
mError:
StatusBar1.Panels(1).text = ""
            
    If Err.Number <> 0 Then MsgBox Err.Description
End Sub


Private Sub Form_Load()
    CenterMe Me
    gBranch = "HO"
    
End Sub
Private Sub ItemAdd(mItemCode As String, mItemName As String, Optional mF012 As String, Optional mF013 As String, Optional mF014 As String, Optional mF015 As String, Optional mF016 As String, Optional mGrade As String, Optional mNoi As String, Optional mODValue As String, Optional mSpec As String, Optional mThk As String, Optional mWt As Double, Optional mLength As String)
     Dim rsData As New ADODB.Recordset
     Dim mCode As String
     
     mCode = FindValue("Select Cast(max(cast(Replace(Code,'SSSF','') as int)) as varchar) from Itemmaster Where Code like 'SSSF%' And Grp ='100498'")
     If mCode = "" Then
        mCode = "SSSF1"
     Else
        mCode = Replace(mCode, "SSSF", "")
        mCode = GetSnoIncrease(mCode, False)
        mCode = "SSSF" + CStr(mCode)
     End If
     With rsData
        OpenRsAdd rsData, "ItemMaster", ""
        .AddNew
        NullValueChange rsData
        !Code = mCode
        !Name = mItemName
        !ilength = 0
        !Status = 1
        !Tariff = "73072900"
        !unit = "Kgs"
        !Flag = "L"
        !Grp = "100498"
        !SalesPer = 1
        !PurchPer = 1
        !BaseGr = "000004"
        !lastUpdateOn = Format(Now, "YYYY-MM-DD")
        !GroupTree = "000004@100498@"
        !HWserial = "SPL079"
        !QAReqd = 1
        !SecondUnit = 1
        !Stocking = 2
        !HWserial2 = "SPL079"
        !Packingsize = 1
        !CanSale = 1
        !CanPurch = 1
        !CanMfg = 1
        !Store = "000001"
        !BatchReq = 1
        !BatchType = 1
        !SalesUnit = "Kgs"
        !PurchaseUnit = "Kgs"
        !IssueUnit = "Kgs"
        !PGSTCode = "HSN18"
        !ItemType = "I"
        !HSNCode = "73072300"
        .Update
        .Close
     End With
     
     With rsData
        OpenRsAdd rsData, "Unitconversion", ""
        .AddNew
        NullValueChange rsData
        !Code = mCode
        !Unit1Code = "Pcs"
        !ShortName = "Kgs"
        !Factor1 = 1
        !Sno = 1
        !Operator1 = "*"
        !HWserial = "SPL079"
        !HWserial2 = "SPL079"
        !Authids = ""
        !Equation = "Qty/" & mWt
        !RevEquation = "Qty2*" & mWt
        .Update
        .Close
     End With
     
     With rsData
        OpenRsAdd rsData, "UnitRates", ""
        .AddNew
        NullValueChange rsData
        !Code = mCode
        !HWserial = "SPL079"
        !HWserial2 = "SPL079"
        !Salesrate = 0
        !unit = "Pcs"
        !PurchRate = 0
        !BaseRelation = "RATE*" & mWt
        !BaseRevRelation = "RATE/" & mWt
        !Authids = "SUPER"
        .Update
        .Close
     End With
     
     With rsData
        OpenRsAdd rsData, "Addon@P", ""
        .AddNew
        NullValueChange rsData
        !CheckedAddons = 0
        !Code = mCode
        !F001 = ""
        !F012 = mF012
        !F013 = mF013
        !F014 = mF014
        !F015 = mF015
        !F016 = mF016
        !HWserial = "SPL079"
        !HWserial2 = "SPL079"
        !Authids = ""
        .Update
        .Close
     End With
     If mGrade <> "" Then
        With rsData
           OpenRsAdd rsData, "Allocated", ""
           .AddNew
           NullValueChange rsData
           !Code = mCode
           !Flag = "P"
           !allocation = "GRADE"
           !DispRow = 0
           !DispCol = 0
           !Dft = Trim(Replace(mGrade, " ", "")) + "^"
           !DisplayOrder = "1"
           !Descr = "GRADE"
           !HWserial = "SPL079"
           !HWserial2 = "SPL079"
           !Authids = ""
           .Update
           .Close
        End With
     End If
     If mNoi <> "" Then
        With rsData
           OpenRsAdd rsData, "Allocated", ""
           .AddNew
           NullValueChange rsData
           !Code = mCode
           !Flag = "P"
           !allocation = "NOI"
           !DispRow = 0
           !DispCol = 0
           !Dft = mNoi + "^"
           !DisplayOrder = "1"
           !Descr = "SIZE1"
           !HWserial = "SPL079"
           !HWserial2 = "SPL079"
           !Authids = ""
           .Update
           .Close
        End With
    End If
    If mLength <> "" Then
        With rsData
           OpenRsAdd rsData, "Allocated", ""
           .AddNew
           NullValueChange rsData
           !Code = mCode
           !Flag = "P"
           !allocation = "LENGTH"
           !DispRow = 0
           !DispCol = 0
           !Dft = mLength + "^"
           !DisplayOrder = "1"
           !Descr = "LENGTH"
           !HWserial = "SPL079"
           !HWserial2 = "SPL079"
           !Authids = ""
           .Update
           .Close
        End With
    End If
    If mODValue <> "" Then
        With rsData
           OpenRsAdd rsData, "Allocated", ""
           .AddNew
           NullValueChange rsData
           !Code = mCode
           !Flag = "P"
           !allocation = "OD"
           !DispRow = 0
           !DispCol = 0
           !Dft = mODValue + "^"
           !DisplayOrder = "1"
           !Descr = "SIZE2"
           !HWserial = "SPL079"
           !HWserial2 = "SPL079"
           !Authids = ""
           .Update
           .Close
        End With
    End If
    If mSpec <> "" Then
        With rsData
           OpenRsAdd rsData, "Allocated", ""
           .AddNew
           NullValueChange rsData
           !Code = mCode
           !Flag = "P"
           !allocation = "SPEC"
           !DispRow = 0
           !DispCol = 0
           !Dft = mSpec + "^"
           !DisplayOrder = "1"
           !Descr = "SPEC"
           !HWserial = "SPL079"
           !HWserial2 = "SPL079"
           !Authids = ""
           .Update
           .Close
        End With
    End If
      If mThk <> "" Then
        With rsData
           OpenRsAdd rsData, "Allocated", ""
           .AddNew
           NullValueChange rsData
           !Code = mCode
           !Flag = "P"
           !allocation = "THK"
           !DispRow = 0
           !DispCol = 0
           !Dft = Trim(mThk) + "^"
           !DisplayOrder = "1"
           !Descr = "SPEC"
           !HWserial = "SPL079"
           !HWserial2 = "SPL079"
           !Authids = ""
           .Update
           .Close
        End With
    End If
    
End Sub

