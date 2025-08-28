VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmGRNAuthorisation 
   Appearance      =   0  'Flat
   BackColor       =   &H0080FFFF&
   Caption         =   "GRN Authorise"
   ClientHeight    =   8700
   ClientLeft      =   3150
   ClientTop       =   1635
   ClientWidth     =   14370
   BeginProperty Font 
      Name            =   "Arial"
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
   ScaleHeight     =   8700
   ScaleWidth      =   14370
   Begin VB.ComboBox CmbValue 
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
      Height          =   330
      ItemData        =   "GRNAuthorisation.frx":0000
      Left            =   7680
      List            =   "GRNAuthorisation.frx":000A
      TabIndex        =   15
      Top             =   2160
      Visible         =   0   'False
      Width           =   2535
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      Caption         =   "Book Name"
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
      Height          =   855
      Left            =   8160
      TabIndex        =   13
      Top             =   120
      Width           =   5775
      Begin VB.ComboBox CmbBookName 
         Height          =   360
         Left            =   240
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Top             =   360
         Width           =   5295
      End
   End
   Begin VB.TextBox txtValue 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFF00&
      BorderStyle     =   0  'None
      Height          =   360
      Left            =   3000
      TabIndex        =   12
      Top             =   1095
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.CommandButton cmdGrnUnAuthorise 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      Caption         =   "&UnAuthorise"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   12720
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   8040
      Width           =   1335
   End
   Begin VB.CommandButton cmdGrnAuthorise 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Authorise"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   11400
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   8040
      Width           =   1335
   End
   Begin VB.CommandButton cmdData 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Get Data"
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
      Left            =   12720
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1200
      Width           =   1335
   End
   Begin VB.TextBox txtQty 
      Height          =   360
      Left            =   1560
      TabIndex        =   11
      Top             =   8760
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Data Range"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   240
      TabIndex        =   8
      Top             =   120
      Width           =   4455
      Begin MSComCtl2.DTPicker txtDateFrom 
         Height          =   375
         Left            =   840
         TabIndex        =   1
         Top             =   360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   115146753
         CurrentDate     =   40985
      End
      Begin MSComCtl2.DTPicker txtDateTo 
         Height          =   375
         Left            =   2760
         TabIndex        =   2
         Top             =   360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         OLEDropMode     =   1
         Format          =   115146753
         CurrentDate     =   40985
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "From"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   240
         TabIndex        =   10
         Top             =   360
         Width           =   615
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "To"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2400
         TabIndex        =   9
         Top             =   360
         Width           =   255
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00C0FFFF&
      Caption         =   "View Data"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   4800
      TabIndex        =   0
      Top             =   120
      Width           =   3255
      Begin VB.OptionButton optUnAuthorise 
         BackColor       =   &H00C0FFFF&
         Caption         =   "UnAuthorised"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1680
         TabIndex        =   4
         Top             =   360
         Value           =   -1  'True
         Width           =   1455
      End
      Begin VB.OptionButton optAuthorise 
         BackColor       =   &H00C0FFFF&
         Caption         =   "Authorised"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   360
         Width           =   1335
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GrdIndentAuth 
      Height          =   6135
      Left            =   240
      TabIndex        =   16
      Top             =   1800
      Width           =   13815
      _ExtentX        =   24368
      _ExtentY        =   10821
      _Version        =   393216
      Cols            =   11
      FixedCols       =   0
      RowHeightMin    =   350
      BackColorFixed  =   12648447
      BackColorBkg    =   16777215
      AllowUserResizing=   3
      Appearance      =   0
      FormatString    =   $"GRNAuthorisation.frx":001F
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   11
   End
End
Attribute VB_Name = "FrmGRNAuthorisation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim mRs As New ADODB.Recordset
Dim mStr As String
Dim mRow As Integer, mCol As Integer, mValueqty As String, mOPt As String
Public mUserID As String

Private Sub CmbValue_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        GrdIndentAuth.TextMatrix(mRow, mCol) = CmbValue.text
        CmbValue.Visible = False
    End If
End Sub

Private Sub cmdData_Click()
    On Error Resume Next
    Dim mdateFrom As String, mDateTo As String
    Dim mprefix As String, msrl As String, mtype As String
    
    mdateFrom = Format(txtDateFrom.Value, "DD-MMM-YYYY")
    mDateTo = Format(txtDateTo.Value, "DD-MMM-YYYY")
    
    mOPt = IIf(optAuthorise.Value = True, "A", "N")
    If CmbBookName.text = "" Then
        MsgBox "Please select book name", vbOKOnly + vbInformation
        Exit Sub
    End If
   
   '  mStr = "Select P.Type,Master.name as Party,P.Srl,'',Convert(Varchar,P.Docdate,103) as Docdate," _
   '         & "  '',Im.Name,P.AuthIds,P.YearCode,'' as Remark,P.Qty,P.Amt as Amount from Stock As S " _
   '        & "  inner Join Purchase as P On S.Branch = P.Branch And S.YearCode = P.YearCode And S.Type=P.Type  And S.Prefix=P.Prefix And " _
   '        & "  s.Srl = P.Srl" _
   '        & "  inner join ItemMaster As Im On S.Code=Im.code " _
   '        & "  inner join master On master.code = P.code " _
   '        & "  inner Join OrdersStk as O On S.OrdNumber=O.YearCode+O.type+o.Prefix+o.Sno+o.Srl "

    If gBranch = "SLCHND" Then
        mStr = "Select P.Type,Master.Name as PartyName,P.Srl,Convert(varchar(10),P.Docdate,103) as Docdate,'',P.AuthIds,P.YearCode,'' as Remarks,P.Qty,P.Amt,F125 as LRNO,F126 as VehicleNo,F129 as TrName,F130 as Driver,F131 as DriverLicNo From Purchase P " _
           & " Left outer JOin AddonIC On P.Branch = AddonIC.Branch And P.Yearcode = AddonIC.Yearcode " _
           & " And P.Type = AddonIC.Type And P.Prefix = AddonIC.Prefix And P.Srl = AddonIC.Srl " _
           & " inner join master On master.code = P.code Where P.Branch ='" + gBranch + "' And P.docdate Between '" + mdateFrom + "' And '" + mDateTo + "' And Left(P.Authorise,1)='" + mOPt + "' And P.Type = '" + Right(CmbBookName.text, 3) + "' "
    Else
        mStr = "Select P.Type,Master.Name as PartyName,P.Srl,Convert(varchar(10),P.Docdate,103) as Docdate,'',P.AuthIds,P.YearCode,'' as Remarks,P.Qty,P.Amt,F004 as LRNO,F005 as VehicleNo,F124 as TrName,F125 as Driver,F126 as DriverLicNo From Purchase P " _
           & " Left outer JOin AddonIC On P.Branch = AddonIC.Branch And P.Yearcode = AddonIC.Yearcode " _
           & " And P.Type = AddonIC.Type And P.Prefix = AddonIC.Prefix And P.Srl = AddonIC.Srl " _
           & " inner join master On master.code = P.code Where P.Branch ='" + gBranch + "' And P.docdate Between '" + mdateFrom + "' And '" + mDateTo + "' And Left(P.Authorise,1)='" + mOPt + "' And P.Type = '" + Right(CmbBookName.text, 3) + "' "
    End If
    OpenRsView mRs, "", "", mStr, ""
    
    If mRs.RecordCount > 0 Then
        GrdIndentAuth.Visible = True
        cmdGrnAuthorise.Visible = True
        cmdGrnUnAuthorise.Visible = True
        Set GrdIndentAuth.DataSource = mRs
        GrdIndentAuth.CellBackColor = vbWhite
        GrdIndentAuth.ColWidth(4) = 0
        GrdIndentAuth.ColWidth(3) = 1500
        GrdIndentAuth.ColWidth(7) = 1300
        GrdIndentAuth.ColWidth(8) = 1300
        GrdIndentAuth.ColWidth(9) = 1300
        GrdIndentAuth.ColWidth(10) = 2535
        GrdIndentAuth.ColWidth(12) = 2535
        
        mRs.Close
    Else
        MsgBox "Data Is null", vbOKCancel + vbApplicationModal, "GRN Authorise"
        GrdIndentAuth.Visible = False
        cmdData.Visible = True
        mRs.Close
    End If
    
    If optUnAuthorise.Value = True Then
        cmdGrnUnAuthorise.Enabled = False
        cmdGrnAuthorise.Enabled = True
    Else
        cmdGrnUnAuthorise.Enabled = True
        cmdGrnAuthorise.Enabled = False
    End If
End Sub

Private Sub cmdGrnAuthorise_Click()
    'On Error Resume Next
    Dim mtype As String, mprefix As String, mSno As String, msrl As String, i As Integer, mYearCode As String
        With GrdIndentAuth
           For i = 0 To .Rows - 1
                 .Row = i
               If .CellBackColor = vbGreen Then
                    If .TextMatrix(.Row, 10) <> "" And .TextMatrix(.Row, 11) <> "" And .TextMatrix(.Row, 12) <> "" And .TextMatrix(.Row, 13) <> "" And .TextMatrix(.Row, 14) <> "" Then
                        mtype = GrdIndentAuth.TextMatrix(.Row, 0)
                        mprefix = GrdIndentAuth.TextMatrix(.Row, 6)
                        msrl = GrdIndentAuth.TextMatrix(.Row, 2)
                        mSno = GrdIndentAuth.TextMatrix(.Row, 3)
                        Dim mDocDate As String
                        mDocDate = Format(Now, "dd-mmm-yyyy")
                        mYearCode = GetYearCode(mDocDate)
                        
                        Dim mQuery As String
                    
                        mQuery = "Update stock set YearCode = '" + mYearCode + "',Authids = '" + mUserID + "', Docdate = '" + Format(mDocDate, "dd-mmm-yyyy") + "',Authorise='A00',NotInStock=0,QcDone=1,TouchValue=" + CStr(Format(Now, "yyyymmddhhmmss")) + "" _
                            & " where Branch='" + gBranch + "' And  YearCode='" + mprefix + "' And Type='" + mtype + "' And " _
                            & "  Srl='" + msrl + "'"
            
                        
                        CnnDatabase.Execute mQuery
                        
                        If gBranch = "SLCHND" Then
                            'F125 as LRNO,F126 as VehicleNo,F129 as TrName,F130 as Driver,F131 as DriverLicNo
                            mQuery = "Update AddonIC Set YearCode = '" + mYearCode + "',F125 = '" + .TextMatrix(.Row, 10) + "',F126 = '" + .TextMatrix(.Row, 11) + "',F129 = '" + .TextMatrix(.Row, 12) + "',F130 ='" + .TextMatrix(.Row, 12) + "',F131 ='" + .TextMatrix(.Row, 13) + "' where   Branch='" + gBranch + "' And  YearCode='" + mprefix + "' and Type ='" + mtype + "' And Srl='" + msrl + "'"
                        Else
                            mQuery = "Update AddonIC Set YearCode = '" + mYearCode + "',F004 = '" + .TextMatrix(.Row, 10) + "',F005 = '" + .TextMatrix(.Row, 11) + "',F124 = '" + .TextMatrix(.Row, 12) + "',F125 ='" + .TextMatrix(.Row, 12) + "',F126 ='" + .TextMatrix(.Row, 13) + "' where   Branch='" + gBranch + "' And  YearCode='" + mprefix + "' and Type ='" + mtype + "' And Srl='" + msrl + "'"
                        End If
                        CnnDatabase.Execute mQuery
                        
                        
                        CnnDatabase.Execute ("Update Purchase set YearCode = '" + mYearCode + "',Authids = '" + mUserID + "', Docdate = '" + Format(mDocDate, "dd-mmm-yyyy") + "',Authorise='A00' where  Branch='" + gBranch + "' And   YearCode='" + mprefix + "' and Type ='" + mtype + "' And Srl='" + msrl + "'")
                        
                        CnnDatabase.Execute ("Update Ledger set YearCode = '" + mYearCode + "',Authids = '" + mUserID + "', Docdate = '" + Format(mDocDate, "dd-mmm-yyyy") + "',Authorise='A00' where  Branch='" + gBranch + "' And   YearCode='" + mprefix + "' and Type ='" + mtype + "' And Srl='" + msrl + "'")
                        
                        CnnDatabase.Execute ("Update Addon@D set YearCode = '" + mYearCode + "',Authids = '" + mUserID + "', Docdate = '" + Format(mDocDate, "dd-mmm-yyyy") + "',Authorise='A00' where  Branch='" + gBranch + "' And   YearCode='" + mprefix + "' and Type ='" + mtype + "' And Srl='" + msrl + "'")
                        
                        CnnDatabase.Execute ("Update AddonIC set YearCode = '" + mYearCode + "',Authids = '" + mUserID + "', Docdate = '" + Format(mDocDate, "dd-mmm-yyyy") + "',Authorise='A00' where  Branch='" + gBranch + "' And   YearCode='" + mprefix + "' and Type ='" + mtype + "' And Srl='" + msrl + "'")
                        
                        CnnDatabase.Execute ("Update OutStanding set YearCode = '" + mYearCode + "',Authids = '" + mUserID + "', Docdate = '" + Format(mDocDate, "dd-mmm-yyyy") + "',Authorise='A00' where  Branch='" + gBranch + "' And   YearCode='" + mprefix + "' and Type ='" + mtype + "' And Srl='" + msrl + "'")
                        
                        If gBranch = "SLCHND" Then
                                                                                                    'F125 as LRNO,F126 as VehicleNo,F129 as TrName,F130 as Driver,F131 as DriverLicNo
                            CnnDatabase.Execute ("Update AddonIC set YearCode = '" + mYearCode + "',F125 ='" + GrdIndentAuth.TextMatrix(.Row, 10) + "' ,F126 = '" + GrdIndentAuth.TextMatrix(.Row, 11) + "',F129 ='" + GrdIndentAuth.TextMatrix(.Row, 12) + "',F130 ='" + GrdIndentAuth.TextMatrix(.Row, 13) + "',F131 ='" + GrdIndentAuth.TextMatrix(.Row, 14) + "'  Where  Branch='" + gBranch + "' And   YearCode='" + mprefix + "' and Type ='" + mtype + "' And Srl='" + msrl + "'")
                        Else
                            CnnDatabase.Execute ("Update AddonIC set YearCode = '" + mYearCode + "',F004 ='" + GrdIndentAuth.TextMatrix(.Row, 10) + "' ,F005 = '" + GrdIndentAuth.TextMatrix(.Row, 11) + "',F124 ='" + GrdIndentAuth.TextMatrix(.Row, 12) + "',F125 ='" + GrdIndentAuth.TextMatrix(.Row, 13) + "',F126 ='" + GrdIndentAuth.TextMatrix(.Row, 14) + "'  Where  Branch='" + gBranch + "' And   YearCode='" + mprefix + "' and Type ='" + mtype + "' And Srl='" + msrl + "'")
                        End If
                        MsgBox "Selected GRN Authorised", vbOKOnly + vbInformation
                    Else
                        MsgBox "GRN No. " + .TextMatrix(.Row, 2) + " is not authorised, addon blank not allowed", vbOKOnly + vbInformation
                    End If
               End If
            Next
        End With
        
        cmdData_Click
End Sub
Private Sub cmdGrnUnAuthorise_Click()
      Dim mtype As String, mprefix As String, mSno As String, msrl As String, i As Integer, mDocDate As String, mYearCode As String
      On Error Resume Next
        With GrdIndentAuth
           
            For i = 0 To .Rows - 1
                 .Row = i
                If .CellBackColor = vbGreen Then
                    mtype = GrdIndentAuth.TextMatrix(.Row, 0)
                    mprefix = GrdIndentAuth.TextMatrix(.Row, 6)
                    msrl = GrdIndentAuth.TextMatrix(.Row, 2)
                    mSno = GrdIndentAuth.TextMatrix(.Row, 3)
                    mDocDate = Format(Now, "dd/mm/yyyy")
                    mYearCode = GetYearCode(mDocDate)
                    Dim mChlnnumber As String
                    Dim mQuery As String
                    mQuery = ""
                    mQuery = "Update Stock Set YearCode = '" + mYearCode + "',Authids = '" + mUserID + "', Docdate = '" + Format(mDocDate, "dd-mmm-yyyy") + "', Authorise='N00',NotInStock=1,QcDone=0,TouchValue=" + CStr(Format(Now, "yyyymmddhhmmss")) + ""
                    mQuery = mQuery + " where  Branch='" + gBranch + "' And  YearCode='" + mprefix + "' And Type='" + mtype + "' And Srl='" + msrl + "'"
        
                    CnnDatabase.Execute mQuery
                    
                    CnnDatabase.Execute "Update Purchase set YearCode = '" + mYearCode + "',Authids = '" + mUserID + "', Docdate = '" + Format(mDocDate, "dd-mmm-yyyy") + "',Authorise='N00' where  Branch='" + gBranch + "' And   YearCode='" + mprefix + "' and Type ='" + mtype + "' And Srl='" + msrl + "'"
                    
                    CnnDatabase.Execute "Update Ledger set YearCode = '" + mYearCode + "',Authids = '" + mUserID + "', Docdate = '" + Format(mDocDate, "dd-mmm-yyyy") + "',Authorise='N00' where   Branch='" + gBranch + "' And  YearCode='" + mprefix + "' and Type ='" + mtype + "' And Srl='" + msrl + "'"
                    
                    CnnDatabase.Execute "Update Addon@D set YearCode = '" + mYearCode + "',Authids = '" + mUserID + "', Docdate = '" + Format(mDocDate, "dd-mmm-yyyy") + "',Authorise='N00' where   Branch='" + gBranch + "' And  YearCode='" + mprefix + "' and Type ='" + mtype + "' And Srl='" + msrl + "'"
                    
                    CnnDatabase.Execute "Update AddonIC set YearCode = '" + mYearCode + "',Authids = '" + mUserID + "', Docdate = '" + Format(mDocDate, "dd-mmm-yyyy") + "',Authorise='N00' where   Branch='" + gBranch + "' And  YearCode='" + mprefix + "' and Type ='" + mtype + "' And Srl='" + msrl + "'"
                    
                    CnnDatabase.Execute ("Update OutStanding set YearCode = '" + mYearCode + "',Authids = '" + mUserID + "', Docdate = '" + Format(mDocDate, "dd-mmm-yyyy") + "',Authorise='N00' where  Branch='" + gBranch + "' And   YearCode='" + mprefix + "' and Type ='" + mtype + "' And Srl='" + msrl + "'")
                End If
            Next
        End With
        MsgBox "Selected GRN UnAuthorised", vbOKOnly + vbInformation
        cmdData_Click
        GrdIndentAuth.CellBackColor = vbWhite
End Sub

Private Sub Form_Load()
    gBranch = "SLCHND"
    'gBranch = "HO"
    GrdIndentAuth.Visible = False
    
    txtDateFrom.Value = Now
    txtDateTo.Value = Now
    cmdGrnAuthorise.Visible = False
    cmdGrnUnAuthorise.Visible = False
    Me.Top = 100
    Me.Height = 9270
    Me.Width = 14610
    If gBranch = "SLCHND" Then
        comboboxaddfromdata CmbBookName, "Select Name+'-'+Code as BookName From DocTypes Where Subtype ='IC' And Left(code,1)<>'%' And Branch ='" + gBranch + "' and Code in ('IRD','GSM')", "BOOKName"
    Else
        comboboxaddfromdata CmbBookName, "Select Name+'-'+Code as BookName From DocTypes Where Subtype ='IC' And Left(code,1)<>'%' And Branch ='" + gBranch + "'", "BOOKName"
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    Unload Me
    Unload FrmPassWord
End Sub
Private Sub GrdIndentAuth_Click()
    
'    mCol = GrdIndentAuth.ColSel
'    mRow = GrdIndentAuth.RowSel
'    If mCol = 9 Or mCol = 12 Then
'        GrdIndentAuth.Col = mCol
'        GrdIndentAuth.Row = mRow
'        txtValue.Move GrdIndentAuth.Left + GrdIndentAuth.CellLeft, GrdIndentAuth.Top + GrdIndentAuth.CellTop, GrdIndentAuth.CellWidth, GrdIndentAuth.CellHeight
'        txtValue.text = GrdIndentAuth.TextMatrix(mRow, mCol)
'        txtValue.Visible = True
'        txtValue.SetFocus
'        On Error Resume Next
'    End If
End Sub
Private Sub GrdIndentAuth_DblClick()
    On Error Resume Next
    Dim i As Integer
    mRow = GrdIndentAuth.RowSel
    mCol = GrdIndentAuth.ColSel
    If mCol >= 10 And mCol <= 14 Then
        With GrdIndentAuth
            .Row = mRow: .Col = mCol
            If mCol = 10 Or mCol = 12 Then
                CmbValue.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth
                CmbValue.Visible = True
                CmbValue.SetFocus
            Else
                txtValue.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth, .CellHeight
                txtValue.text = .TextMatrix(mRow, mCol)
                txtValue.Visible = True
                txtValue.SetFocus
            End If
        End With
    End If
    If mCol < 10 Then
        With GrdIndentAuth
           .Row = .RowSel
                For i = 0 To (.Cols - 1)
                    .Col = i
                    
                    If .CellBackColor = vbGreen Then
                        .CellBackColor = vbWhite
                    Else
                        .CellBackColor = vbGreen
                    End If
                Next
        End With
    End If
End Sub

Private Sub optAuthorise_Click()
    cmdGrnAuthorise.Enabled = False
    cmdGrnUnAuthorise.Enabled = True
End Sub

Private Sub optUnAuthorise_Click()
    cmdGrnUnAuthorise.Enabled = False
    cmdGrnAuthorise.Enabled = True
End Sub
Private Sub txtValue_Change()
    GrdIndentAuth.TextMatrix(mRow, mCol) = txtValue.text
    If mCol = 9 Then
        GrdIndentAuth.TextMatrix(mRow, 8) = Val(Val(GrdIndentAuth.TextMatrix(mRow, 7)) - Val(GrdIndentAuth.TextMatrix(mRow, 9)))
    End If
    If mCol < 10 Then
        If Val(txtValue.text) > Val(GrdIndentAuth.TextMatrix(mRow, 7)) And mCol <> 12 Then
            MsgBox "Rejected Qty not allowed more than Invoice Qty"
            txtValue.text = 0
        End If
    End If
End Sub

Private Sub txtValue_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
         txtValue.Visible = False
    End If
End Sub

Public Function GetYearCode(mDate As String) As String
    '10041103
    GetYearCode = ""
    mDate = MMddYY(mDate)
    GetYearCode = "0010104"
    GetYearCode = GetYearCode + IIf(Month(mDate) <= 3, CStr(Year(mDate) - 1), CStr(Year(mDate)))
End Function
