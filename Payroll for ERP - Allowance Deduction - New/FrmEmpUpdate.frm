VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmEmpUpdate 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0C000&
   BorderStyle     =   0  'None
   ClientHeight    =   9180
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15015
   BeginProperty Font 
      Name            =   "Calibri"
      Size            =   9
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
   ScaleHeight     =   9180
   ScaleWidth      =   15015
   ShowInTaskbar   =   0   'False
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
      ForeColor       =   &H80000008&
      Height          =   520
      Left            =   0
      ScaleHeight     =   495
      ScaleWidth      =   14985
      TabIndex        =   9
      Top             =   8640
      Width           =   15015
      Begin XButtons.XButton cmdExcel 
         Height          =   510
         Left            =   120
         TabIndex        =   10
         Top             =   0
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   900
         ForeColor       =   0
         Caption         =   "Excel"
         Picture         =   "FrmEmpUpdate.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   528340
      End
      Begin XButtons.XButton Command1 
         Height          =   510
         Left            =   13560
         TabIndex        =   11
         Top             =   0
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   900
         ForeColor       =   0
         Caption         =   "&Update in Tfat"
         Picture         =   "FrmEmpUpdate.frx":0872
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   528340
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
      ForeColor       =   &H80000008&
      Height          =   680
      Left            =   0
      ScaleHeight     =   645
      ScaleWidth      =   14985
      TabIndex        =   3
      Top             =   0
      Width           =   15015
      Begin XButtons.XButton cmdClose 
         Height          =   645
         Left            =   14400
         TabIndex        =   5
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   1138
         ImageLeft       =   21
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   856050
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Popular - Employee Update"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   495
         Left            =   120
         TabIndex        =   4
         Top             =   120
         Width           =   4455
      End
   End
   Begin VB.TextBox txtExcelFile 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   350
      Left            =   1440
      TabIndex        =   0
      ToolTipText     =   "Click here to fetch excel file"
      Top             =   840
      Width           =   3735
   End
   Begin MSComDlg.CommonDialog cmdlExcel 
      Left            =   5400
      Top             =   -360
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      DialogTitle     =   "Select Excel (xls) file "
      FileName        =   "*.xls"
      Filter          =   "*.xls"
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridData 
      Height          =   7215
      Left            =   120
      TabIndex        =   2
      Top             =   1320
      Width           =   14655
      _ExtentX        =   25850
      _ExtentY        =   12726
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   400
      BackColorFixed  =   16761024
      BackColorBkg    =   16777215
      AllowUserResizing=   3
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin XButtons.XButton CmdGenerate 
      Height          =   390
      Left            =   5400
      TabIndex        =   8
      Top             =   840
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   688
      ForeColor       =   0
      Caption         =   "&Generate"
      Picture         =   "FrmEmpUpdate.frx":0BC4
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   856010
   End
   Begin VB.Label lblEmp 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   10080
      TabIndex        =   7
      Top             =   840
      Width           =   735
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Nos Of Employee :"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   7920
      TabIndex        =   6
      Top             =   840
      Width           =   1935
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Select File"
      BeginProperty Font 
         Name            =   "Segoe UI Semibold"
         Size            =   9.75
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   840
      Width           =   1215
   End
End
Attribute VB_Name = "FrmEmpUpdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



    Public gDataBase As String, gDataBaseGen As String, gDataBaseGenStr As String, gSQLServer As String, mAc As String
    Private m_iMin As Long ' min value
    Private m_iValue As Long ' current counter value
    Private m_iMaxValue As Long ' max counter value
    Private m_sWidth As Single ' progress bar width
    Public mBal As Double
    Public mBroker As String, mHPA As String
    Public mModelname As String
    Public xLib As New TfatStdLib
    Public rsmain As New ADODB.Recordset, mPWD As String
    Public cnn As New ADODB.Connection, mSqlServer As String
    Public Cnndatabase As New ADODB.Connection
    Public mlx As Long, mly   As Long, gHWSERial As String, gUser As String
    Public gBranch As String, mItemcode As String, mitemCodeTfat As String
    Dim WorkBook As New Excel.WorkBook, wSheet As New Excel.Worksheet, i As Integer, rsOutst As New ADODB.Recordset
    Public TempEmployee As String, TempEmpFamily As String, TempEmpAddress As String, TempAddon
    Public mEmpId As String, mEmpCompid As String, mEmpName As String, mJoinDate As String, mBirthDate As String, mEpfAppl As String, mEsicAppl As String
    Public mMarried As String, mSex As String, mReligion As String, mBranch As String, mDepartment As String, mPost As String
    Public mAdrl1 As String, mAdrl2 As String, mAdrl3 As String, mCity As String, mDistrict As String, mState As String, mPincode As String
    Public mNativeAdrl1 As String, mNativeAdrl2 As String, mNativeAdrl3 As String, mNativeCity As String, mNativeDistrict As String, mNativeState As String, mNativePincode As String
    Public mEmailid As String, mESICName As String, mESICRel As String, mEsicAddress As String
    Public mFlyName1 As String, mFlyDOB1 As String, mFlyRel1 As String, mFlyCity1 As String, mFlyState1 As String, mFlyAddress1 As String, mFlyPer1 As String
    Public mFlyName2 As String, mFlyDOB2 As String, mFlyRel2 As String, mFlyCity2 As String, mFlyState2 As String, mFlyAddress2 As String, mFlyPer2 As String
    Public mFlyName3 As String, mFlyDOB3 As String, mFlyRel3 As String, mFlyCity3 As String, mFlyState3 As String, mFlyAddress3 As String, mFlyPer3 As String
    Public mMobileNo As String, mContactNo As String, mBankACNo As String, mBank As String, mBankBranch As String, mPrevEmp As String
    Public mEPFNo As String, mESICNO As String, mBasic As String, mTDSAppl As String, mProfAppl As String, mEducation As String, mSenior As String, mWorkingday As String, mPaymentBy As String

Private Sub cmdClose_Click()
    Unload Me
    frmSettings.Visible = True
    frmSettings.Width = 3390
    frmSettings.Show
End Sub

Private Sub cmdExcel_Click()
            Dim Excel As Excel.Application, WorkBook As WorkBook, wSheet As Worksheet, mFactor As Currency, mRow As Integer, mCol As Integer
    
    Set Excel = New Excel.Application
    Set WorkBook = Excel.Workbooks.Add
    Set wSheet = WorkBook.ActiveSheet
    With wSheet.Rows
        'Report Heading
        mRow = 1
        '.Cells(2, 1) = Griddata.TextMatrix(1, 0)
        .Cells(3, 1) = GridData.TextMatrix(1, 0)
        .Cells(4, 1) = GridData.TextMatrix(1, 0)
        .Cells(5, 1) = GridData.TextMatrix(1, 0)
        '.Cells(6, 1) = Griddata.TextMatrix(1, 0)
        '.Cells(7, 1) = Griddata.TextMatrix(1, 0)
        
'        .Cells(2, 1).HorizontalAlignment = xlCenter
'        .Cells(3, 1).HorizontalAlignment = xlCenter
'        .Cells(4, 1).HorizontalAlignment = xlCenter
'        .Cells(5, 1).HorizontalAlignment = xlCenter
'        .Cells(6, 1).HorizontalAlignment = xlCenter
'
''        .Cells(2, 1).VerticalAlignment = xlCenter
'        .Cells(3, 1).VerticalAlignment = xlCenter
'        .Cells(4, 1).VerticalAlignment = xlCenter
'        .Cells(5, 1).VerticalAlignment = xlCenter
'        .Cells(6, 1).VerticalAlignment = xlCenter
'
        .Font.Name = GridData.Font.Name
        .Font.Size = GridData.Font.Size
        Dim n As Integer, i As Integer
        For i = 0 To GridData.Rows - 1
            mCol = 0
            For n = GridData.FixedCols To GridData.Cols - 1
                .Cells(mRow, n) = GridData.TextMatrix(i, n)
            Next
            mRow = mRow + 1
        Next
        wSheet.Columns("A:Z").AutoFit
    End With
    Me.MousePointer = vbDefault
    Excel.Visible = True

End Sub

Private Sub CmdGenerate_Click()
        If txtExcelFile.Text = "" Then
            MsgBox "Please select xls file", vbOKOnly + vbInformation
            Exit Sub
        End If
        Set WorkBook = Excel.Workbooks.Open(txtExcelFile.Text)
        Set wSheet = WorkBook.Sheets(1)
        Dim i As Integer, n As String
        With wSheet
              Dim i1 As Long
              Dim j1 As Long
              Dim iMin As Long
              Dim iMax As Long
              iMin = CLng(Val(2))
              iMax = CLng(Val(2000))
              'InitProgress iMin, iMax
              txtExcelFile.Enabled = False
              
              Xmain.gsDbDbf.Execute "Delete from " + TempEmployee + ""
              Xmain.gsDbDbf.Execute "Delete from " + TempEmpFamily + ""
              Xmain.gsDbDbf.Execute "Delete from " + TempEmpAddress + ""
              Xmain.gsDbDbf.Execute "Delete from " + TempAddon + ""
       
              For i = 4 To 2000
                    If .Cells(i, 7) <> "" Then
                        If mEmpId = "" Then
                            mEmpId = GetSnoIncrease("", 6, "Employee", "Empid", "Branch='" + gBranch + "'")
                        Else
                            mEmpId = GetSnoIncrease(mEmpId, 6, "", "", "")
                        End If
                        If mEmpId = "" Then mEmpId = "100001"
                        mEmpName = .Cells(i, 7)
                        mEmpName = FindValue("Select Name From Employee Where branch ='" + gBranch + "' And Name ='" + mEmpName + "'")
                        If mEmpName = "" Then
                            If .Cells(i, 2) = "NA" Then
                                mEpfAppl = "0"
                                mEPFNo = ""
                            Else
                                mEpfAppl = 1
                                mEPFNo = .Cells(i, 2)
                            End If
                            If .Cells(i, 3) = "NA" Then
                                mEsicAppl = "0"
                                mESICNO = ""
                            Else
                                mEsicAppl = "1"
                                mESICNO = .Cells(i, 3)
                            End If
                            If .Cells(i, 4) <> "" And .Cells(i, 5) <> "" And .Cells(i, 6) <> "" Then
                                mJoinDate = Format(CStr(.Cells(i, 4)) + "/" + CStr(.Cells(i, 5)) + "/" + CStr(.Cells(i, 6)), "DD/MM/YYYY")
                            Else
                                mJoinDate = ""
                            End If
                            
                            If .Cells(i, 9) <> "" And .Cells(i, 10) <> "" And .Cells(i, 11) <> "" Then
                                mBirthDate = Format(CStr(.Cells(i, 9)) + "/" + CStr(.Cells(i, 10)) + "/" + CStr(.Cells(i, 11)), "DD/MM/YYYY")
                            Else
                                mBirthDate = ""
                            End If
                            If .Cells(i, 7) <> "" Then
                                mEmpName = .Cells(i, 7)
                            Else
                                mEmpName = ""
                            End If
                            
                            If .Cells(i, 12) = "MARRIED" Then
                                mMarried = "1"
                            Else
                                mMarried = "0"
                            End If
                            
                            If .Cells(i, 13) = "MALE" Then
                                mSex = "M"
                            Else
                                mSex = "F"
                            End If
                            
                            If .Cells(i, 15) <> "" Then
                                mReligion = .Cells(i, 15)
                            Else
                                mReligion = ""
                            End If
                            
                            
                            If .Cells(i, 16) <> "" Then
                                mBranch = .Cells(i, 16)
                            Else
                                mBranch = ""
                            End If
                            
                            If .Cells(i, 17) <> "" Then
                                mDepartment = .Cells(i, 17)
                            Else
                                mDepartment = ""
                            End If
                            
                            If .Cells(i, 18) <> "" Then
                                mPost = .Cells(i, 18)
                            Else
                                mPost = ""
                            End If
                            
                            If .Cells(i, 19) <> "" Then
                                mAdrl1 = .Cells(i, 19)
                            Else
                                mAdrl1 = ""
                            End If
                            
                            If .Cells(i, 20) <> "" Then
                                mAdrl2 = .Cells(i, 20)
                            Else
                                mAdrl2 = ""
                            End If
                            
                            If .Cells(i, 21) <> "" Then
                                mAdrl3 = .Cells(i, 21)
                            Else
                                mAdrl3 = ""
                            End If
                            
                            mCity = .Cells(i, 22)
                            mDistrict = .Cells(i, 23)
                            mState = .Cells(i, 24)
                            mPincode = .Cells(i, 25)
                            'mCountry = FindValue("Select Code From " + gDataBaseGenStr + "TfatCountry Where Name = '" + .Cells(i, 25) + "'")
                        
                            If CStr(.Cells(i, 26)) = "SAME AS PRESENT" Then
                                mNativeAdrl1 = mAdrl1
                                mNativeAdrl2 = mAdrl2
                                mNatvieadrl3 = mAdrl3
                                mNativeCity = mCity
                                mNativeDistrict = mDistrict
                                mNativeState = mState
                                mNativePincode = mPin
                            Else
                                mNativeAdrl1 = CStr(.Cells(i, 26))
                                mNativeAdrl2 = .Cells(i, 27)
                                mNatvieadrl3 = .Cells(i, 28)
                                mNativeCity = .Cells(i, 29)
                                mNativeDistrict = .Cells(i, 30)
                                mNativeState = .Cells(i, 31)
                                mNativePincode = .Cells(i, 32)
                            End If
                            
                            mEmailid = .Cells(i, 33)
                            
                            'Addons
                            mESICName = .Cells(i, 34)
                            mESICRel = .Cells(i, 35)
                            
                            If .Cells(i, 36) = "As per Present Address" Then
                                mEsicAddress = mAdrl1 + " " + mAdrl2 + " " + mAdrl3 + " " + mCity + "-" + mPin + " " + mState
                            ElseIf .Cells(i, 36) = "As per Permanent Address" Then
                                mEsicAddress = mNativeAdrl1 + " " + mNativeAdrl2 + " " + mNativeAdrl3 + " " + mNativeCity + "-" + mNativePin + " " + mNativeState
                            Else
                                mEsicAddress = ""
                            End If
                            
                            mMobileNo = .Cells(i, 61)
                            
                            '''over
                            
                            If .Cells(i, 37) = "NA" Then
                                mFlyName1 = ""
                                mFlyRel1 = ""
                                mFlyPer1 = ""
                                mFlyAddress1 = ""
                                mFlyCity1 = ""
                                mFlyDOB1 = ""
                                mFlyState1 = ""
                                
                                mFlyName2 = ""
                                mFlyRel2 = ""
                                mFlyPer2 = ""
                                mFlyAddress2 = ""
                                mFlyCity2 = ""
                                mFlyDOB2 = ""
                                mFlyState2 = ""
                                
                                mFlyName3 = ""
                                mFlyRel3 = ""
                                mFlyPer3 = ""
                                mFlyAddress3 = ""
                                mFlyCity3 = ""
                                mFlyDOB3 = ""
                                mFlyState3 = ""
                           End If
                                
                           If .Cells(i, 37) <> "NA" Or .Cells(i, 37) = "" Then
                                mFlyName1 = .Cells(i, 37)
                                mFlyDOB1 = .Cells(i, 38)
                                mFlyRel1 = .Cells(i, 39)
                                mFlyCity1 = .Cells(i, 41)
                                mFlyState1 = .Cells(i, 42)
                                mFlyAddress1 = .Cells(i, 43)
                                mFlyPer1 = .Cells(i, 44)
                           End If
                                
                           If .Cells(i, 45) <> "NA" Or .Cells(i, 45) = "" Then
                                mFlyName2 = .Cells(i, 45)
                                mFlyDOB2 = .Cells(i, 46)
                                mFlyRel2 = .Cells(i, 47)
                                mFlyCity2 = .Cells(i, 48)
                                mFlyState2 = .Cells(i, 49)
                                mFlyAddress2 = .Cells(i, 50)
                                mFlyPer2 = .Cells(i, 51)
                           End If
                                
                           If .Cells(i, 52) <> "NA" Or .Cells(i, 52) = "" Then
                                mFlyName3 = .Cells(i, 52)
                                mFlyDOB3 = .Cells(i, 53)
                                mFlyRel3 = .Cells(i, 54)
                                mFlyCity3 = .Cells(i, 56)
                                mFlyState3 = .Cells(i, 57)
                                mFlyAddress3 = .Cells(i, 58)
                                mFlyPer3 = .Cells(i, 59)
                           End If
                                
                           mContactNo = .Cells(i, 62)
                           mBankACNo = .Cells(i, 63)
                           mBank = .Cells(i, 64)
                           mBankBranch = .Cells(i, 65)
                           mPrevEmp = .Cells(i, 66)
                           mBasic = .Cells(i, 69)
                           mEducation = .Cells(i, 70)
                           mWorkingday = .Cells(i, 72)
                           mAc = .Cells(i, 74)
                           If UCase(.Cells(i, 73)) = "CHEQUE" Then
                                mPaymentBy = 1
                           ElseIf UCase(.Cells(i, 73)) = "TRANSFER" Then
                                mPaymentBy = 2
                           Else
                                mPaymentBy = 0
                           End If
                           
                           If .Cells(i, 68) <> "NA" Then
                                mTDSAppl = 1
                           Else
                                mTDSAppl = 0
                           End If
                           If .Cells(i, 67) <> "NA" Then
                                mProfAppl = 1
                           Else
                                mProfAppl = 0
                           End If
                           If .Cells(i, 71) <> "NA" Then
                                mSenior = 1
                           Else
                                mSenior = 0
                           End If
                           
                           
                           
                           If FindValue("Select Name From Employee Where branch ='" + gBranch + "' And Name ='" + mEmpName + "'") <> "" Then
                                n = i
                                wSheet.Range("G" + n, "G" + n).Font.Color = vbRed
                           ElseIf FindValue("Select Religion From Religion Where Branch = '" + gBranch + "' And Religion = '" + mReligion + "'") = "" Then
                                n = i
                                wSheet.Range("O" + n, "O" + n).Font.Color = vbRed
                           ElseIf FindValue("Select Grade From Grade where Branch ='" + gBranch + "' And Grade ='" + mBranch + "'") = "" Then
                                n = i
                                wSheet.Range("P" + n, "P" + n).Font.Color = vbRed
                           ElseIf FindValue("Select Name From Dept Where Branch ='" + gBranch + "' And Name ='" + mDepartment + "'") = "" Then
                                n = i
                                wSheet.Range("Q" + n, "Q" + n).Font.Color = vbRed
                           ElseIf FindValue("Select Post From Post Where Branch ='" + gBranch + "' And Post = '" + mPost + "'") = "" Then
                                n = i
                                wSheet.Range("R" + n, "R" + n).Font.Color = vbRed
                           Else
                                UpdateEmployee
                           End If
                        Else
                            n = i
                            wSheet.Range("G" + n, "G" + n).Font.Color = vbRed
                        End If
                       ' SetProgress i
                    End If
              Next
        End With
        txtExcelFile.Enabled = True
        WorkBook.Save
        WorkBook.Close
        'MsgBox "Succesfully Updated", vbOKOnly + vbInformation
        'Unload Me
        Dim Rs As New ADODB.Recordset
        
        Dim mstr As String
        mstr = "Select Case When ESICAppl = 0 Then 'NA' Else ESICNO END ESICNO,Case When PFAppl = 0 Then 'NA' Else PFNO END as PF," _
             & "   Convert(varchar(10),DOJ,103) as JoinDate,Name,Convert(varchar(10),DOB,103) as BirthDate,case When TA2.Married='1' Then 'Married' Else 'Unmarried' End as MaritialStatus," _
             & "   Case When TA2.sex = 'M' Then 'Male' Else 'Female' End as Gender,(select Religion From Religion  Where Branch = T.Branch and Code = ta2.religionno) as Religion," _
             & "   (select Name From Dept where T.deptno = dept.Code And Branch = T.Branch) as Department ,(select Post From Post where T.PostNo = Post.Code And Branch = T.Branch) as Post," _
             & "   Add1,Add2,Add3,City,Pin,District,State,Tel1,F002 as MobileNo,f003 as ESICNominee,f004 as ESICADDRESS  ,f005 as ESICRelationship" _
             & "    From " + TempEmployee + "  t " _
             & "   Left Outer Join " + TempEmpAddress + " tA2 On t.empid = TA2.Empid" _
             & "   Left outer Join " + TempAddon + " T3 on T.Empid = T3.Code"
        
        Rs.CursorLocation = adUseClient
        Rs.Open mstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    
        If Rs.EOF <> True Then
            Set GridData.DataSource = Rs
            GridData.ColWidth(0) = 0
            lblEmp.Caption = GridData.Rows - 1
        Else
            GridData.Clear
            lblEmp.Caption = 0
        End If
        
        Rs.Close
End Sub

Private Sub Command1_Click()
    Xmain.gsDbDbf.Execute " Insert Into Employee Select * from " + TempEmployee + " Where Name Not in (select Name From Employee Where Branch ='" + gBranch + "')"
    Xmain.gsDbDbf.Execute " Insert Into EmpAddress Select * from " + TempEmpAddress + " Where Empid not in (select Empid From EmpAddress Where Branch ='" + gBranch + "')"
    Xmain.gsDbDbf.Execute " Insert Into EmpFamily Select * from " + TempEmpFamily + "  Where EmpCode not in (select EmpCode From EmpFamily Where Branch ='" + gBranch + "')"
    Xmain.gsDbDbf.Execute " Insert Into Addon@E Select * from " + TempAddon + " Where code not in (select Code From Addon@E Where Branch ='" + gBranch + "')"
    MsgBox "Successfully updated"
    Xmain.gsDbDbf.Execute "Drop Table " + TempEmployee + ""
    Xmain.gsDbDbf.Execute "Drop Table " + TempEmpAddress + ""
    Xmain.gsDbDbf.Execute "Drop Table " + TempEmpFamily + ""
    Xmain.gsDbDbf.Execute "Drop Table " + TempAddon + ""
    
    Unload Me
    frmSettings.Show
    frmSettings.Visible = True
End Sub

Private Sub Form_Load()
    FrmEmployee.Top = 100
    gHWSERial = "SL215"
    gHWSERial = "SL215"
    Set cnn = Nothing
    cnn.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    Dim rsmain As New ADODB.Recordset, mPWD As String
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", cnn, adOpenStatic, adLockReadOnly, adCmdText
    If rsmain.EOF = False Then
        gDataBase = rsmain.Fields("databasename")
        gDataBaseGen = rsmain.Fields("nTfatset")
        gDataBaseGenStr = rsmain.Fields("nTfatset") + ".dbo."
        mSqlServer = rsmain.Fields("servername")
        gSQLServer = mSqlServer
        mPWD = IIf(IsNull(rsmain!Password) = True, "", rsmain!Password)
    End If
    rsmain.Close
    'Cnn.Close

                
    Dim mconnstr As String
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;Password='" & mPWD & "';server=" + mSqlServer + ";Initial Catalog=" + gDataBase
    Set Cnndatabase = Nothing
    Cnndatabase.ConnectionString = mconnstr
    Cnndatabase.Open
    Cnndatabase.CommandTimeout = 500
    
    TempEmployee = TempFileCreate("Employee", "")
    TempEmpFamily = TempFileCreate("EmpFamily", "")
    TempEmpAddress = TempFileCreate("EmpAddress", "")
    TempAddon = TempFileCreate("Addon@E", "")
End Sub

Private Sub Image3_Click()

End Sub

Private Sub txtExcelFile_dblClick()
    With cmdlExcel
            .InitDir = App.Path
            .ShowOpen
            txtExcelFile.Text = cmdlExcel.FileName
    End With
End Sub
Public Function TempFileCreate(ByVal xbasetable As String, xSqlstr As String)
    TempFileCreate = ""
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open "select max(name) as name from sysobjects where name like '%TempOth%'", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.EOF = False Then
       TempFileCreate = Mid(Rs.Fields("name"), 8, Len(Rs.Fields("name")) - 1)
    End If
    Rs.Close
    If TempFileCreate <> "" Then
        TempFileCreate = "TempOth" + Trim(Str(Val(TempFileCreate) + 1))
    Else
        TempFileCreate = "TempOth10001"
    End If
    Rs.CursorLocation = adUseClient
    If TempFileCreate <> "" Then
        If xSqlstr = "" Then
            Rs.Open "select * into " + TempFileCreate + " from " + xbasetable + " where 1=2", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        Else
            Rs.Open "select * into " + TempFileCreate + " from " + xbasetable + " where " + xSqlstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        End If
    End If
End Function
Public Function tempfiledelete(ByVal xTable As String)
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open "select name from sysobjects where name='" + xTable + "'", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.EOF = False Then
        Rs.Close
        Rs.CursorLocation = adUseClient
        Rs.Open "drop table " + xTable, Cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
    Else
        Rs.Close
    End If
End Function

Public Function FindValue(ByVal mSqlStr As String)
    On Error GoTo mError
    Dim Rs As New ADODB.Recordset
    FindValue = ""
    Rs.CursorLocation = adUseClient
    Rs.Open mSqlStr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.RecordCount > 0 Then FindValue = Rs.Fields(0)
    If IsNull(FindValue) = True Then FindValue = ""
    Rs.Close
mError:
    If Err.Number <> 0 Then MsgBox Err.Description
End Function

Public Function OpenRsAdd(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), Cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
End Function

Public Function OpenRsView(ByVal xDb As ADODB.Recordset, Optional ByVal mDataBase As String = "", Optional ByVal mCond As String = "", Optional ByVal mField As String = "", Optional ByVal mSqlStr As String = "", Optional ByVal mOrder As String = "", Optional ByVal mGroup As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(Trim(mSqlStr) <> "", mSqlStr, "Select " + IIf(Trim(mField) <> "", mField, "*") + " From " + mDataBase + IIf(mCond <> "", " Where " + mCond, " ") + IIf(mGroup <> "", " Group By " + mGroup, " ") + IIf(mOrder <> "", " Order By " + mOrder, " ")), Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
End Function

Public Function NullValueCheck(xdatabase As ADODB.Recordset)
    Dim i As Integer
    For i = 0 To xdatabase.Fields.Count - 1
        If (xdatabase.Fields(i).Value = Empty Or IsNull(xdatabase.Fields(i).Value) = True) And InStr(UCase(xdatabase.Fields(i).Name), "KEY") = 0 Then
            If xdatabase.Fields(i).Type = 200 Then  'varchar
                xdatabase.Fields(i) = ""
            ElseIf xdatabase.Fields(i).Type = 202 Then  'varchar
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
        
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL" Then xdatabase.Fields(i).Value = gHWSERial
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL2" Then xdatabase.Fields(i).Value = gHWSERial
        If UCase(xdatabase.Fields(i).Name) = "AUTHIDS" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "AUTHORISE" Then xdatabase.Fields(i).Value = "A00"
        If UCase(xdatabase.Fields(i).Name) = "ENTEREDBY" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "BRANCH" Then xdatabase.Fields(i).Value = gBranch
        If UCase(xdatabase.Fields(i).Name) = "TOUCHVALUE" Then xdatabase.Fields(i).Value = TouchValueGet
    Next
End Function


Public Function TouchValueGet() As Currency
    Dim mstr As String
    TouchValueGet = Val(Format(FindValue("Select getdate()"), "YYYYMMDDHHMM"))
End Function

Public Function GetSnoIncrease(mSno As String, mlength As Integer, Optional mTable As String = "", Optional mField As String = "", Optional mCond As String = "")
    If mTable = "" Then
        mSno = CStr(Val(mSno) + 1)
    Else
        mSno = CStr(Val(FindData(mTable, "IsNull(Max(" + mField + "),0)", mCond)) + 1)
    End If
    If Len(mSno) < mlength Then
        mSno = "1" + Replace(Space(mlength - Len(mSno) - 1), " ", "0") + mSno
    End If
    GetSnoIncrease = mSno
End Function

Public Function UpdateEmployee()
    Dim rsData As New ADODB.Recordset
    OpenRsAdd rsData, TempEmployee
    With rsData
        .AddNew
        NullValueCheck rsData
        !Empid = mEmpId
        !Name = mEmpName
        !DeptNo = FindValue("Select Code From Dept Where Branch ='" + gBranch + "' And Name ='" + mDepartment + "'")
        !PostNoJoin = FindValue("Select Code From Post Where Branch ='" + gBranch + "' And Post = '" + mPost + "'")
        !Postno = FindValue("Select Code From Post Where Branch ='" + gBranch + "' And Post = '" + mPost + "'")
        !Gradeno = FindValue("Select GradeNO From Grade where Branch ='" + gBranch + "' And Grade ='" + mBranch + "'")
        !cateno = FindValue("Select CAteno From EmpCategory Where Branch ='" + gBranch + "' And Category ='" + mDepartment + "'")
        
        If mJoinDate = "" Then mJoinDate = "01/01/1900"
        !DOJ = Format(mJoinDate, "DD-mmm-yyyy")
        If mBirthDate = "" Then
            mBirthDate = "01/01/1900"
        End If
        !DOB = Format(Replace(mBirthDate, "`", ""), "dd-mmm-yyyy")
        !DOI = !DOJ
        !DOL = "01-Apr-2055"
        !DOR = !DOL
        !Emptype = 1
        !EmpCompId = !Empid
        !AccNo = mBankACNo
        !pfappl = mEpfAppl
        !PFNO = mEPFNo
        !ESICappl = mEsicAppl
        !EsicNo = mESICNO
        !tdsappl = mTDSAppl
        !Branch = gBranch
        !HwSerial = gHWSERial
        !HwSerial2 = gHWSERial
        !UptoDate = Format(Now, "dd-mmm-yyyy")
        !TouchValue = Format(Now, "yyyymmddhhmmss")
        !Authorise = "A00"
        !Authids = "SUPER"
        !EnteredBy = "SUPER"
        !Status = "W"
        !WKDays = 6
        !PayMode = mPaymentBy
        !ProfAppl = mProfAppl
        !Basic = Val(mBasic)
        .Update
        .Close
    End With
    OpenRsAdd rsData, TempAddon
    With rsData
        .AddNew
        NullValueCheck rsData
        !Code = mEmpId
        '!Branch = gBranch
        '!HWSerial = gHWSERial
        '!HWSerial2 = gHWSERial
        '!Touchvalue = Format(Now, "yyyymmddhhmmss")
        '!Authorise = "A00"
        '!Authids = "SUPER"
        '!EnteredBy = "SUPER"
        !F002 = mMobileNo
        !F003 = mESICName
        !F004 = mEsicAddress
        !F005 = mESICRel
        !f006 = mAc
        .Update
        .Close
    End With
    
    If mFlyName1 <> "" Then
        OpenRsAdd rsData, TempEmpFamily
        With rsData
            .AddNew
            NullValueCheck rsData
            !EmpCode = mEmpId
            !Branch = gBranch
            !FlyMemName = mFlyName1
            !FlyMemEmpAdd = mFlyAddress1
            If UCase(mFlyDOB1) = "NA" Or mFlyDOB1 = "" Then
                !FlyMemDOB = "01/01/1900"
            Else
                !FlyMemDOB = mFlyDOB1
            End If
            !Relation = mFlyRel1
            !CPRNumber = mFlyPer1
            !HwSerial = gHWSERial
            !HwSerial2 = gHWSERial
            !TouchValue = Format(Now, "yyyymmddhhmmss")
            !Authorise = "A00"
            !Authids = "SUPER"
            !EnteredBy = "SUPER"
            .Update
            .Close
        End With
    End If
    If mFlyName2 <> "" Then
        OpenRsAdd rsData, TempEmpFamily
        With rsData
            .AddNew
            NullValueCheck rsData
            !EmpCode = mEmpId
            !FlyMemName = mFlyName2
            !FlyMemEmpAdd = mFlyAddress2
            If UCase(mFlyDOB1) = "NA" Or mFlyDOB1 = "" Then
                !FlyMemDOB = "01/01/1900"
            Else
                !FlyMemDOB = mFlyDOB1
            End If
            !Relation = mFlyRel2
            !CPRNumber = mFlyPer2
            !Branch = gBranch
            !HwSerial = gHWSERial
            !HwSerial2 = gHWSERial
            !TouchValue = Format(Now, "yyyymmddhhmmss")
            !Authorise = "A00"
            !Authids = "SUPER"
            !EnteredBy = "SUPER"
            .Update
            .Close
        End With
    End If
    If mFlyName3 <> "" Then
        OpenRsAdd rsData, TempEmpFamily
        With rsData
            .AddNew
            NullValueCheck rsData
            !EmpCode = mEmpId
            !Branch = gBranch
            !FlyMemName = mFlyName3
            !FlyMemEmpAdd = mFlyAddress3
            If UCase(mFlyDOB1) = "NA" Or mFlyDOB1 = "" Then
                !FlyMemDOB = "01/01/1900"
            Else
                !FlyMemDOB = mFlyDOB1
            End If
            !Relation = mFlyRel3
            !CPRNumber = mFlyPer3
            !HwSerial = gHWSERial
            !HwSerial2 = gHWSERial
            !TouchValue = Format(Now, "yyyymmddhhmmss")
            !Authorise = "A00"
            !Authids = "SUPER"
            !EnteredBy = "SUPER"
            .Update
            .Close
        End With
    End If
    
    
    OpenRsAdd rsData, TempEmpAddress
    With rsData
        .AddNew
        NullValueCheck rsData
        !Empid = mEmpId
        !Sex = mSex
        !Married = mMarried
        !Type = 1
        !Add1 = Trim(mAdrl1)
        !Add2 = Trim(mAdrl2)
        !Add3 = Trim(mAdrl3)
        !City = mCity
        !Pin = mPincode
        !District = mDistrict
        !State = IIf(mState = "GJ", "GUJARAT", mState)
        !CountryNo = "1"
        !SeniorCitizen = mSenior
        !nAdd1 = Trim(mNativeAdrl1)
        !nAdd2 = Trim(mNativeAdrl2)
        !nAdd3 = Trim(mNativeAdrl3)
        !nCity = Trim(mNativeCity)
        !nPin = mNativePincode
        !nDistrict = mNativeDistrict
        !nState = IIf(mNativeState = "GJ", "GUJARAT", mNativeState)
        !nCountryNo = "1"
        !Email = mEmailid
        !Tel1 = mContactNo
        !ReligionNo = FindValue("Select Code From Religion Where Branch = '" + gBranch + "' And Religion = '" + mReligion + "'")
        !Branch = gBranch
        !HwSerial = gHWSERial
        !HwSerial2 = gHWSERial
        !TouchValue = Format(Now, "yyyymmddhhmmss")
        !Authorise = "A00"
        !Authids = "SUPER"
        !EnteredBy = "SUPER"
        !EduQuali = mEducation
        .Update
        .Close
    End With
End Function

Public Function FindData(mTable As String, mField As String, Optional mCond As String = "", Optional mDataType As String = "T", Optional mSqlStr As String = "", Optional mTSGeneral As Boolean = False)
    If mDataType = "N" Then
        mField = "IsNull(" + mField + ",0)"
    Else
        mField = "IsNull(" + mField + ",'')"
    End If
    
    If mTSGeneral = True Then mTable = "TSGeneral.Dbo." + mTable
    
    Dim rsFind As New ADODB.Recordset
    rsFind.CursorLocation = adUseClient
    rsFind.Open IIf(mSqlStr <> "", mSqlStr, "Select " + mField + " from " + mTable + IIf(mCond <> "", " Where " + mCond, "")), Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsFind.RecordCount > 0 Then
        FindData = rsFind.Fields(0)
    End If
    rsFind.Close
End Function

Private Sub InitProgress(ByVal iMin As Long, ByVal iMax As Long)
    ' get progress bar width
   ' m_sWidth = Me.lblBack.Width
    ' save min value for further calculations
    m_iMin = iMin
    ' calculate max counter value
    If iMin = 1 Then
        m_iMaxValue = iMax
    Else
        m_iMaxValue = Abs(iMax - iMin)
        If iMin < 1 Then
            m_iMaxValue = m_iMaxValue + 1
        End If
    End If
    ' set initial counter value
    m_iValue = 1
End Sub

 



