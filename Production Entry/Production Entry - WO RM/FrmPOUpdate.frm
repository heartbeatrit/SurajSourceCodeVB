VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmPOUpdate 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   9240
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   14265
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
   ScaleHeight     =   9240
   ScaleWidth      =   14265
   Begin VB.ComboBox CmbType 
      Height          =   360
      Left            =   1680
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   15
      Top             =   1440
      Width           =   5535
   End
   Begin VB.PictureBox PicCurr 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   615
      Left            =   3960
      ScaleHeight     =   585
      ScaleWidth      =   6105
      TabIndex        =   10
      Top             =   600
      Visible         =   0   'False
      Width           =   6135
      Begin VB.TextBox txtCurrRate 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   5040
         TabIndex        =   13
         Top             =   120
         Width           =   855
      End
      Begin VB.ComboBox CmbCurrName 
         Height          =   360
         Left            =   1440
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   120
         Width           =   1815
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Curr. Rate"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   495
         Left            =   3840
         TabIndex        =   14
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Curr. Name"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   495
         Left            =   120
         TabIndex        =   11
         Top             =   120
         Width           =   1335
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   615
      Left            =   1680
      ScaleHeight     =   615
      ScaleWidth      =   2175
      TabIndex        =   6
      Top             =   600
      Width           =   2175
      Begin VB.OptionButton OptExport 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Export"
         ForeColor       =   &H80000008&
         Height          =   615
         Left            =   1080
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   0
         Width           =   975
      End
      Begin VB.OptionButton OptDomestic 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Domestic"
         ForeColor       =   &H80000008&
         Height          =   615
         Left            =   0
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   0
         Width           =   1095
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridOA 
      Height          =   6735
      Left            =   120
      TabIndex        =   4
      Top             =   1920
      Width           =   13935
      _ExtentX        =   24580
      _ExtentY        =   11880
      _Version        =   393216
      RowHeightMin    =   450
      BackColorFixed  =   12632256
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   3
      Top             =   8865
      Width           =   14265
      _ExtentX        =   25162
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
      Left            =   10560
      TabIndex        =   0
      Tag             =   "8"
      Top             =   600
      Width           =   1260
      _ExtentX        =   2223
      _ExtentY        =   1032
      ForeColor       =   0
      Caption         =   "Import Excel"
      Picture         =   "FrmPOUpdate.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   5638040
   End
   Begin XButtons.XButton cmdExit 
      Height          =   585
      Left            =   12960
      TabIndex        =   2
      Top             =   600
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   1032
      ForeColor       =   0
      Caption         =   "E&xit"
      Picture         =   "FrmPOUpdate.frx":04CF
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   5638040
   End
   Begin XButtons.XButton cmdSave 
      Height          =   585
      Left            =   11880
      TabIndex        =   5
      Top             =   600
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   1032
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmPOUpdate.frx":0A29
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   5638040
   End
   Begin VB.Label Label5 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "BOOK TYPE"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   120
      TabIndex        =   16
      Top             =   1440
      Width           =   1335
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "SELECT TYPE"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   120
      TabIndex        =   9
      Top             =   720
      Width           =   1335
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Quotation Import And Export From  Excel"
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
      Picture         =   "FrmPOUpdate.frx":0F83
      Stretch         =   -1  'True
      Top             =   0
      Width           =   18975
   End
End
Attribute VB_Name = "FrmPOUpdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
    Dim i As Integer, mTempStock As String, mTempPurchase As String, msrl As String, mSno As String
    
Private Sub CmbCurrName_Click()
    txtCurrRate.text = Val(FindValue("Select isnuLL(CurrRate,0) FROM " + gnTfatSet + ".dbo.TfatCountry WHERE CurCode='" + CmbCurrName.text + "' Order By Name"))
End Sub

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
    If OptDomestic.Value = False And OptExport.Value = False Then
        MsgBox "Please Select Type Export/Domestic", vbOKOnly + vbInformation
        Exit Sub
    End If
    If CmbType.text = "" Then
        MsgBox "Please Select Book Type", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If OptExport.Value = True Then
        If Val(txtCurrRate.text) = 0 Then
            MsgBox "Please Enter Currency Rate", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
    mTempStock = TempFileCreate("Ordersstk", "")
    mTempPurchase = TempFileCreate("Orders", "")
    If Dir(App.Path + "\Orders.xls") = "" Then
        MsgBox "Please check  " + App.Path + "\Orders.xls is not present", vbOKOnly + vbInformation
        Exit Sub
    End If
    Dim WorkBook As New Excel.WorkBook, wSheet As New Excel.Worksheet, i As Integer, mMenu As String, mStr As String, mGrp As String, mGrp1 As String
    Set WorkBook = Excel.Workbooks.Open(App.Path + "\Orders.xls")
    Set wSheet = WorkBook.Sheets(1)
    Dim mPartycode As String, mOrdNumber As String, mOrdDate As String, mRatea As Double, mNarr As String, mDocDate As String
    Dim mItemCode As String, n As Integer, mSrNo As String, mtype As String, mprefix As String, mRate As Double, mRate2 As Double
    With wSheet
        For i = 2 To 1000
            If .Cells(i, 1) = "" Then Exit For
            StatusBar1.Panels(1).text = "Updating row number " & i & ""
            mPartycode = Replace(.Cells(i, 3), "'", " ")
            mPartycode = FindValue("Select Code From Master  Where Name ='" + mPartycode + "'")
            
            If mPartycode = "" Then
                n = i
                wSheet.Range("C" + CStr(n), "C" + CStr(n)).Font.Color = vbRed
            End If
            mItemCode = CStr(FindValue("Select Code From Addon@P  Where F015 ='" + CStr(.Cells(i, 5)) + "'"))
            If mItemCode = "" Then
                ItemAdd CStr(.Cells(i, 5)), CStr(.Cells(i, 6)), CStr(.Cells(i, 25)), CStr(.Cells(i, 26)), CStr(.Cells(i, 27)), CStr(wSheet.Cells(i, 20)), CStr(wSheet.Cells(i, 21)), CStr(wSheet.Cells(i, 22)), CStr(wSheet.Cells(i, 23)), CStr(wSheet.Cells(i, 24)), Val(.Cells(i, 10))
                mItemCode = CStr(FindValue("Select Code From Addon@P  Where F015 ='" + CStr(.Cells(i, 5)) + "'"))
            End If
            If FindValue("Select isnull(OrdNumber,'') from Orders where Ordnumber = '" + CStr(.Cells(i, 1)) + "' And Code = '" + mPartycode + "' And Branch='" + gBranch + "'") <> "" Then
                n = i
                wSheet.Range("A" + CStr(n), "A" + CStr(n)).Font.Color = vbRed
            End If
            mSrNo = Val(mSrNo) + 1
            If .Cells(i, 1) <> "" And .Cells(i, 3).Font.Color <> vbRed And mPartycode <> "" And mItemCode <> "" Then
                Dim mStore As String
                If mPartycode <> "" Then
                       'If OptDomestic.Value = True Then
                       '     mtype = "ODS"
                       'Else
                       '     mtype = "OES"
                       'End If
                       
                       mtype = Left(CmbType.text, 3)
                       mDocDate = Format(Now, "DD-MMM-YYYY")
                       mprefix = GetYearCode(mDocDate)
                       mOrdNumber = .Cells(i, 1)
                       mOrdDate = Format(Now, "DD-MMM-YYYY")
                       mRate = FormatNumber(.Cells(i, 9), 4)
                       mRate2 = FormatNumber(Val(.Cells(i, 28)), 4)
                       
                       Dim mNetAmt As Double, mDiscRate As Double, mDiscAmt As Double, mAmt2 As Double, mAmt As Double
                       Dim mSGSTAmt As Double, mCGSTAmt As Double, mIGSTAmt As Double, mTaxable As Double
                       mNetAmt = FormatNumber(.Cells(i, 11), 4)
                       mAmt = FormatNumber(.Cells(i, 14), 4)
                       mDiscRate = FormatNumber(Val(.Cells(i, 12)), 4)
                       mDiscAmt = FormatNumber(Val(.Cells(i, 13)), 4)
                       mNarr = .Cells(i, 16)
                       Dim mQty As Double, mqty2 As Double, mWt As String, mvno As String
                       mQty = FormatNumber(.Cells(i, 7), 2)
                       mqty2 = FormatNumber(.Cells(i, 8), 2)
                       mWt = FormatNumber(.Cells(i, 10), 2)
                       If mvno = "" Or mvno <> .Cells(i, 1) Then
                            Dim mStart As String, mEnd As String
                            msrl = FindValue("Select Isnull(Max(Srl),'') From Orders Where Subtype ='OS' And Type ='" + mtype + "' And YearCode = '" + mprefix + "' And Branch ='" + gBranch + "'")
                            msrl = GetSnoIncrease(msrl, 6)
                            
                            mStart = FindData("DocTypes", "LimitFrom", "Code='" + mtype + "' and Branch='" + gBranch + "'")
                            mEnd = FindData("DocTypes", "LimitTo", "Code='" + mtype + "' and Branch='" + gBranch + "'")
                    
                            If Val(mStart) > Val(msrl) Then msrl = mStart
   
                            If msrl = "" Then msrl = FindValue("Select Isnull(Max(Srl),'') From " + mTempStock + " Where Subtype ='OS' And Type ='" + mtype + "' And YearCode = '" + mprefix + "' And Branch ='" + gBranch + "'")
                            mSno = "00000"
                            mSno = GetSnoIncrease(mSno, 5)
                       Else
                            msrl = msrl
                            mSno = mSno
                            mSno = GetSnoIncrease(mSno, 5)
                       End If
                  If FindValue("Select OrdNumber from Orders where OrdNumber = '" + CStr(.Cells(i, 1)) + "' And Code = '" + mPartycode + "' And Branch='" + gBranch + "'") = "" Then
                       If mvno = "" Or mvno <> .Cells(i, 1) Then
                            Dim rsData As New ADODB.Recordset
                                OpenRsAdd rsData, mTempStock, ""
                                With rsData
                                    .AddNew
                                    NullValueChange rsData
                                    !Type = mtype
                                    !Branch = gBranch
                                    !YearCode = mprefix
                                    !Prefix = "        "
                                    !srl = msrl
                                    !Docdate = MMddYY(mDocDate)
                                    !Sno = mSno
                                    !MainType = "SL"
                                    !SubType = "OS"
                                    !Code = mItemCode
                                    !OtherReference = mOrdNumber
                                    !Qty = mQty
                                    !Pending = mQty
                                    !Party = mPartycode
                                    !Rate = FormatNumber(mRate, 4)
                                    !DiscAmt = FormatNumber(mDiscAmt, 4) * Val(txtCurrRate.text)
                                    !Disc = FormatNumber(mDiscRate, 4)
                                    !taxcode = CStr(wSheet.Cells(i, 15))
                                    '!Amt = FormatNumber(mAmt, 4) * Val(txtCurrRate.text)
                                    If OptDomestic.Value = True Then
                                        !CurrName = "INR"
                                        !CurrRate = 1
                                        !CRate = !Rate
                                        !Amt = FormatNumber(mAmt, 4)
                                    Else
                                        !CurrName = CmbCurrName.text
                                        !CurrRate = txtCurrRate.text
                                        '!Rate = Round(!Amt / !Qty, 2)
                                        !Rate = Round(FormatNumber(mRate, 4) * Val(txtCurrRate.text), 4)
                                        !CRate = Round(mRate, 2)
                                        !Amt = FormatNumber(mAmt, 4) * Val(txtCurrRate.text)
                                    End If
                                    !Authorise = "A00"
                                    !HWserial = "SPL079"
                                    !HWserial2 = "SPL079"
                                    !Narr = mNarr
                                    !rateper = 1
                                    !factor = 1
                                    !unit = "Kgs"
                                    !Qty2 = mqty2
                                    !xThk = CStr(wSheet.Cells(i, 24))
                                    !xSpec = CStr(wSheet.Cells(i, 23))
                                    !xOd = CStr(wSheet.Cells(i, 22))
                                    !xNoi = CStr(wSheet.Cells(i, 21))
                                    !xGrade = CStr(wSheet.Cells(i, 20))
                                    !zQty = !Qty
                                    !Unit2 = "Pcs"
                                    '!unitRate = Round(mRate2 * Val(txtCurrRate.text), 3)
                                    !unitRate = Round(!Amt / Val(!Qty2), 3)
                                    !PerUnit = "Pcs"
                                    .Update
                                    .Close
                                End With
                            mvno = .Cells(i, 1)
                       Else
                             OpenRsAdd rsData, mTempStock, ""
                                With rsData
                                    .AddNew
                                    NullValueChange rsData
                                    !Type = mtype
                                    !Branch = gBranch
                                    !YearCode = mprefix
                                    !Prefix = "        "
                                    !srl = msrl
                                    !Docdate = MMddYY(mDocDate)
                                    !Sno = mSno
                                    !MainType = "SL"
                                    !SubType = "OS"
                                    !Code = mItemCode
                                    !OtherReference = mOrdNumber
                                    !Qty = mQty
                                    !Qty2 = mqty2
                                    !Pending = mQty
                                    !Party = mPartycode
                                    !Rate = FormatNumber(mRate, 4)
                                    !DiscAmt = FormatNumber(mDiscAmt, 4)
                                    !Disc = FormatNumber(mDiscRate, 4)
                                    !taxcode = CStr(wSheet.Cells(i, 15))
                                    !Amt = FormatNumber(mAmt, 4)
                                    !Authorise = "A00"
                                    !HWserial = "SPL079"
                                    !HWserial2 = "SPL079"
                                    !Narr = mNarr
                                    !rateper = 1
                                    !factor = 1
                                    !unit = "Kgs"
                                    !Unit2 = "Pcs"
                                    !xThk = CStr(wSheet.Cells(i, 24))
                                    !xSpec = CStr(wSheet.Cells(i, 23))
                                    !xOd = CStr(wSheet.Cells(i, 22))
                                    !xNoi = CStr(wSheet.Cells(i, 21))
                                    !xGrade = CStr(wSheet.Cells(i, 20))
                                    If OptDomestic.Value = True Then
                                        !CurrName = "INR"
                                        !CurrRate = 1
                                        '!Rate = Round(!Amt / !Qty, 2)
                                        !CRate = !Rate
                                        !Amt = FormatNumber(mAmt, 4)
                                    Else
                                        !CurrName = CmbCurrName.text
                                        !CurrRate = txtCurrRate.text
                                        '!Rate = Round(!Amt / !Qty, 2)
                                        !Rate = Round(FormatNumber(mRate, 4) * Val(txtCurrRate.text), 4)
                                        !CRate = Round(mRate, 2)
                                        !Amt = FormatNumber(mAmt, 4) * Val(txtCurrRate.text)
                                    End If
                                    !Authorise = "A00"
                                    !HWserial = "SPL079"
                                    !HWserial2 = "SPL079"
                                    !Narr = mNarr
                                    !rateper = 1
                                    !factor = 1
                                    !unit = "Kgs"
                                    !Qty2 = mqty2
                                    !xThk = CStr(wSheet.Cells(i, 24))
                                    !xSpec = CStr(wSheet.Cells(i, 23))
                                    !xOd = CStr(wSheet.Cells(i, 22))
                                    !xNoi = CStr(wSheet.Cells(i, 21))
                                    !xGrade = CStr(wSheet.Cells(i, 20))
                                    !zQty = !Qty
                                    !Unit2 = "Pcs"
                                    !unitRate = Round(!Amt / Val(!Qty2), 3)
                                    !PerUnit = "Pcs"
                                    .Update
                                    .Close
                                End With
                            mvno = .Cells(i, 1)
                       End If
                    End If
                End If
            End If
        Next
    End With
        
    If OptDomestic.Value = True Then
        txtCurrRate.text = 1
    End If

        
    Dim rsStock As New ADODB.Recordset, rsPurch As New ADODB.Recordset
    OpenRsView rsStock, "", "", " Select CurrName,CurrRate,Branch,Prefix,SubType,Type,Srl,Docdate,taxcode,Sum(Qty) as Qty,Sum((Qty2*(UnitRate/Currrate))-DiscAmt) as Amt1,Sum(taxable) as Taxable,Sum(taxamt) as taxamt,Sum(addtax) as addtax, Sum(Amt) as Value,OtherReference as Ordnumber,Party From " + mTempStock + " GROUP BY Branch,Prefix,SubType,Type,Srl,Docdate,OtherReference,Party,taxcode,CurrName,Currrate ", ""
    If rsStock.EOF <> True Then
       rsStock.MoveFirst
            Do While rsStock.EOF <> True
                OpenRsAdd rsPurch, mTempPurchase, ""
                With rsPurch
                     .AddNew
                     NullValueChange rsPurch
                     !Branch = gBranch
                     !MainType = "SL"
                     !SubType = rsStock!SubType
                     !Type = rsStock!Type
                     !Prefix = "        "
                     !srl = rsStock!srl
                     !Docdate = rsStock!Docdate
                     !Code = rsStock!Party
                     !OrdNumber = rsStock!OrdNumber
                     !OrdDate = rsStock!Docdate
                     !Amt = Round(rsStock!Value * Val(txtCurrRate.text), 2)
                     !Amt1 = Round(rsStock!Amt1 * Val(txtCurrRate.text), 2)
                     !TaxAmt = rsStock!TaxAmt
                     !Addtax = rsStock!Addtax
                     !Qty = rsStock!Qty
                     !taxcode = rsStock!taxcode
                     !YearCode = GetYearCode(rsStock!Docdate)
                     If OptDomestic.Value = True Then
                        !CurrName = "INR"
                        !CurrRate = 1
                     Else
                        !CurrName = CmbCurrName.text
                        !CurrRate = Val(txtCurrRate.text)
                     End If
                     !Authorise = "A00"
                     !HWserial = "SPL079"
                     !HWserial2 = "SPL079"
                     .Update
                     .Close
                End With
                rsStock.MoveNext
            Loop
    End If
    rsStock.Close
        
'    CnnDatabase.Execute "Insert into Orders Select * from " + mTempStock + ""
'    CnnDatabase.Execute "Insert into Ordersstk Select * from " + mTempPurchase + ""
        
        Dim mRec As New ADODB.Recordset
         mStr = "Select Type,Srl,OtherReference as Ordnumber,(Select Name From Master Where Code = " + mTempStock + ".Party) as Party,(Select F015 From Addon@P Where Code = " + mTempStock + ".Code) as Code,Round(Cast(Qty as Money),2) as Qty,Round(Cast(Qty2 as Money),2) as Qty2,Round(Cast(UnitRate/Currrate as MOney),2) as Rate,Round(Cast(((Qty2*(UnitRate/Currrate))-DiscAmt) as Money),2) as Amt1,(taxable) as Taxable,(taxamt) as taxamt,(addtax) as addtax, Round(Cast(Amt as MOney),2) as Value from " + mTempStock + " Order By Srl"
         mRec.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
        If mRec.EOF <> True Then
            Set GridOA.DataSource = mRec
        End If
        mRec.Close
        GridOA.ColWidth(0) = 0
    'CnnDatabase.CommitTrans
    WorkBook.Save
    WorkBook.Close
    'Unload Me
mError:
StatusBar1.Panels(1).text = ""
            
    If Err.Number <> 0 Then MsgBox Err.Description
End Sub

Private Sub cmdsave_Click()
    'On Error Resume Next
    If GridOA.Rows = 2 And GridOA.TextMatrix(1, 1) = "" Then
        MsgBox "Nothing to save ", vbOKOnly + vbInformation
        Exit Sub
    End If
    CnnDatabase.BeginTrans
        CnnDatabase.Execute "Insert into Ordersstk Select * from " + mTempStock + ""
        CnnDatabase.Execute "Insert into Orders Select * from " + mTempPurchase + ""
        
        CnnDatabase.Execute "Drop table " + mTempStock + ""
        CnnDatabase.Execute "Drop table " + mTempPurchase + ""
    CnnDatabase.CommitTrans
    
    Unload frmmain
    Unload Me
End Sub

Private Sub Form_Load()
    CenterMe Me
    gBranch = "HO"
    If FindValue("SELECT isnull(COLUMN_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Quotestk' AND  COLUMN_NAME = 'Recordkey'") <> "" Then
          CnnDatabase.Execute "Alter table Quotestk Drop Column RecordKey"
    End If
    If FindValue("SELECT isnull(COLUMN_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Quote' AND  COLUMN_NAME = 'Recordkey'") <> "" Then
          CnnDatabase.Execute "Alter table Quotestk Drop Column RecordKey"
    End If
    
    comboboxaddfromdata CmbCurrName, "Select CurCode FROM " + gnTfatSet + ".dbo.TfatCountry WHERE CurName<>'' Order By Name", "CurCode"
    Dim mOAType As String
    mOAType = ReadFile1(App.Path + "\POUpdate.Inf")
    comboboxaddfromdata CmbType, "Select Code+'-'+Name as Book FROM DocTypes WHERE branch='" + gBranch + "' And Code in (" + mOAType + ")", "Book"
    'ListAdd ListGrp, "Select Name from ItemMaster where Flag='G' Order by Name"
End Sub
Private Sub ItemAdd(mItemCode As String, mItemName As String, Optional mF013 As String, Optional mF014 As String, Optional mF015 As String, Optional mGrade As String, Optional mNoi As String, Optional mODValue As String, Optional mSpec As String, Optional mThk As String, Optional mWt As Double)
     Dim rsData As New ADODB.Recordset
     Dim mCode As String
     
     mCode = FindValue("Select Cast(max(cast(Replace(Code,'SSSB','') as int)) as varchar) from Itemmaster Where Code like 'SSSB%' And Grp ='100573'")
     If mCode = "" Then
        mCode = "SSSB1"
     Else
        mCode = Replace(mCode, "SSSB", "")
        mCode = GetSnoIncrease(mCode, False)
        mCode = "SSSB" + CStr(mCode)
     End If
     With rsData
        OpenRsAdd rsData, "ItemMaster", ""
        .AddNew
        NullValueChange rsData
        !Code = mCode
        !Name = mItemName
        !ilength = 0
        !Status = 1
        !Tariff = "73072300"
        !unit = "Kgs"
        !Flag = "L"
        !Grp = "100573"
        !SalesPer = 1
        !PurchPer = 1
        !BaseGr = "000004"
        !lastUpdateOn = Format(Now, "YYYY-MM-DD")
        !GroupTree = "000004@100573@"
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
        '!BaseRelation = "RATE"
        !BaseRevRelation = "RATE/" & mWt
        '!BaseRevRelation = "RATE"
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
        !F012 = mF013
        !F013 = mF014
        !F014 = mF015
        !F015 = mItemCode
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
           !Dft = mGrade + "^"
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
           !Dft = mThk + "^"
           !DisplayOrder = "1"
           !Descr = "THK"
           !HWserial = "SPL079"
           !HWserial2 = "SPL079"
           !Authids = ""
           .Update
           .Close
        End With
     End If
End Sub

Private Sub OptDomestic_Click()
    If OptDomestic.Value = True Then
        PicCurr.Visible = False
    Else
        PicCurr.Visible = True
    End If
End Sub

Private Sub OptExport_Click()
    If OptExport.Value = True Then
        PicCurr.Visible = True
    Else
        PicCurr.Visible = False
    End If
End Sub
