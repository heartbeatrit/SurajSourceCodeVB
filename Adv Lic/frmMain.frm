VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmMain 
   BackColor       =   &H00C0C0C0&
   Caption         =   "Advance Licence Report"
   ClientHeight    =   6480
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5685
   LinkTopic       =   "Form1"
   ScaleHeight     =   6480
   ScaleWidth      =   5685
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdLicno 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Refresh Lic. No."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   480
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   4080
      Width           =   2055
   End
   Begin VB.CommandButton cmdRefresh 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Generate Report"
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
      Left            =   1080
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   5520
      Width           =   3615
   End
   Begin MSComCtl2.DTPicker txtDate 
      Height          =   375
      Left            =   1200
      TabIndex        =   3
      Top             =   360
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   90963969
      CurrentDate     =   39904
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Advance Licence No."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2415
      Left            =   480
      TabIndex        =   0
      Top             =   1440
      Width           =   4695
      Begin VB.CommandButton cmdSelect1 
         Caption         =   ".."
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   8.25
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   4250
         TabIndex        =   2
         Top             =   2040
         Width           =   255
      End
      Begin VB.ListBox ListAdvLic 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1920
         Left            =   240
         Style           =   1  'Checkbox
         TabIndex        =   1
         Top             =   360
         Width           =   3975
      End
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   375
      Left            =   3720
      TabIndex        =   6
      Top             =   360
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   90963969
      CurrentDate     =   43921
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "To "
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
      Left            =   3120
      TabIndex        =   7
      Top             =   360
      Width           =   1695
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Date"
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
      Left            =   360
      TabIndex        =   4
      Top             =   360
      Width           =   1695
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim mSqlStr As String
    Dim CnnDatabase As New ADODB.Connection
    Dim rsFind As New ADODB.Recordset
    Dim gBranch As String, gnTfatset As String
    Dim i As Integer, mYearCode As String
    Dim mDate As String
    Dim mBranch As String, mX As Integer
    Dim mRow As Integer, mCol As Integer
    Dim mLicNo As String
    Dim Excel As Excel.Application, workbook As workbook, wsheet As Worksheet
    
Private Sub cmdRefresh_Click()
    mDate = Format(txtDate.Value, "dd-mmm-yyyy")
    
    'Advance Lic Collect
    mLicNo = ""
    With ListAdvLic
        For i = 0 To .ListCount - 1
            .ListIndex = i
            If .Selected(i) = True Then mLicNo = mLicNo + "'" + .Text + "',"
        Next
    End With
    
    If mLicNo <> "" Then
        mLicNo = Mid(mLicNo, 1, Len(mLicNo) - 1)
    Else
        MsgBox "No licence selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    Dim rsLic As New ADODB.Recordset, mItemCode As String, mRec As Integer, rsGrade As New ADODB.Recordset
    Dim mFileno As String, mMasterCol As Integer, mPurchaseCol As Integer, mSalesCol As Integer, mBalanceCol As Integer, mPurchEligbleCol As Integer, mPurchPlanCol As Integer
    Dim mInfGrade As String
    
    Me.MousePointer = vbHourglass
    
    CnnDatabase.Execute "If (Select Name from Sysobjects where name='TempAdvLic')<>'' Begin Drop Table TempAdvLic End"
    CnnDatabase.Execute "If (Select Name from Sysobjects where name='TempAdvGrade')<>'' Begin Drop Table TempAdvGrade End"
    CnnDatabase.Execute "Create Table TempAdvLic (Code Varchar(35), LicNo Varchar(50),LicDate DateTime,LicExpDate DateTime,FileNo Varchar(50),TotalApp Money,TotalExp Money,TotalImp Money,TotalElg Money,TotalPln Money,TotalBal Money,TotalAppAmt Money,TotalExpAmt Money,TotalImpAmt Money,TotalElgAmt Money,TotalPlnAmt Money,TotalBalAmt Money, )"
    
    If Trim(mLicNo) = "" Then mLicNo = "''"
    
    rsLic.CursorLocation = adUseClient
    rsLic.Open "Select * from AdvLicence where Licno in (" + mLicNo + ") order by Licno", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsLic.EOF = False Then
        
        Set Excel = New Excel.Application
        Set workbook = Excel.Workbooks.Add
        Set wsheet = workbook.ActiveSheet
        
        rsLic.MoveFirst
        mFileno = ""
        Do While rsLic.EOF = False
            mFileno = mFileno + "'" + rsLic!FileNo + "',"
            rsLic.MoveNext
        Loop
        If mFileno <> "" Then
            mFileno = Mid(mFileno, 1, Len(mFileno) - 1)
            Dim mArr() As String
            mArr = Split(ReadFile(App.Path + "\TfatAdvLicGrade.Inf"), "^")
            CnnDatabase.Execute "Select * into TempAdvGrade from (Select distinct xGrade from AdvLicProd where FileNo in (" + mFileno + ")) as a"
            CnnDatabase.Execute "Alter table TempAdvGrade add AltGrade Text"
            CnnDatabase.Execute "Update TempAdvGrade set AltGrade=''"
            rsGrade.CursorLocation = adUseClient
            rsGrade.Open "Select * from TempAdvGrade", CnnDatabase, adOpenKeyset, adLockOptimistic, adCmdText
            If rsGrade.RecordCount > 0 Then
                rsGrade.MoveFirst
                Do While rsGrade.EOF = False
                    CnnDatabase.Execute "Alter Table TempAdvLic Add [App" + rsGrade!xGrade + "] Money,[AppAmt" + rsGrade!xGrade + "] Money,[Exp" + rsGrade!xGrade + "] Money,[ExpAmt" + rsGrade!xGrade + "] Money,[Imp" + rsGrade!xGrade + "] Money,[ImpAmt" + rsGrade!xGrade + "] Money,[Elg" + rsGrade!xGrade + "] Money,[ElgAmt" + rsGrade!xGrade + "] Money,[Pln" + rsGrade!xGrade + "] Money,[PlnAmt" + rsGrade!xGrade + "] Money,[Bal" + rsGrade!xGrade + "] Money,[BalAmt" + rsGrade!xGrade + "] Money  "
                    For i = 0 To UBound(mArr)
                        If InStr(mArr(i), rsGrade!xGrade) <> 0 Then
                            rsGrade!AltGrade = mArr(i)
                            rsGrade.Update
                        Else
                            If rsGrade!AltGrade = "" Then rsGrade!AltGrade = rsGrade!xGrade
                        End If
                    Next
                    rsGrade.MoveNext
                Loop
            End If
        End If
                Dim mQty1 As Double, mVal1 As Double
                            mQty1 = 0: mVal1 = 0
         
        'CnnDatabase.Execute "Update TempAdvGrade set AltGrade=xGrade where Ltrim(Rtrim(Convert(varchar(1000),AltGrade)))=''"
        If rsGrade.RecordCount > 0 Then
            rsLic.MoveFirst
            Do While rsLic.EOF = False
                CnnDatabase.Execute "Insert into TempAdvLic (LicNo,FileNo,LicDate,LicExpDate,TotalApp,TotalExp,TotalElg,TotalImp,TotalPLN,TotalBal) " _
                    & " Values ('" + rsLic!LicNO + "','" + rsLic!FileNo + "','" + Format(rsLic!LicDate, "dd-mmm-yyyy") + "','" + Format(rsLic!LicExpDate, "dd-mmm-yyyy") + "',0,0,0,0,0,0)"
                rsGrade.MoveFirst
                Do While rsGrade.EOF = False
                    CnnDatabase.Execute "Update TempAdvLic set [App" + rsGrade!xGrade + "]=IsNull((select Top 1 Rate from AdvLicProd where FileNo='" + rsLic!FileNo + "' And CharIndex(xGrade,'" + rsGrade!AltGrade + "')<>0),0) where LicNo='" + rsLic!LicNO + "'"
                    CnnDatabase.Execute "Update TempAdvLic set [AppAmt" + rsGrade!xGrade + "]=IsNull((select Top 1 Val from AdvLicProd where FileNo='" + rsLic!FileNo + "' And CharIndex(xGrade,'" + rsGrade!AltGrade + "')<>0),0) where LicNo='" + rsLic!LicNO + "'"
                    Dim mrs As New ADODB.Recordset
'                    mrs.Open "Select YearCode,Type,Prefix,Sno,Srl from Addon@D where Branch  ='HO' And Type in (Select code from doctypes where branch ='HO' And subtype ='XS') and F094 = '" + rsLic!LicNO + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
'                    If mrs.EOF <> True Then
'                        Do While mrs.EOF <> True
'
'                             Dim mRit As New ADODB.Recordset
'                             'mRit.Open "Select isnull(Sum(Abs(Qty)),0) as Qty,Isnull(Sum(Abs(Amt)),0) as Amt From stock Where Branch ='HO' And Subtype = 'XS' And YearCode ='" + mrs.Fields(0) + "' And Type = '" + mrs.Fields(1) + "' And Prefix ='" + mrs.Fields(2) + "' And sno ='" + mrs.Fields(3) + "' And Srl ='" + mrs.Fields(4) + "' And CharIndex(xGrade,'" + rsGrade!AltGrade + "')<>0", CnnDatabase, adOpenDynamic, adLockReadOnly
'                             mRit.Open "Select isnull(Sum(Abs(Qty)),0) as Qty,Isnull(Sum(Abs(Amt)),0) as Amt From Stock Where Branch ='HO' And Subtype = 'XS' And YearCode ='" + mrs.Fields(0) + "' And Type = '" + mrs.Fields(1) + "' And Prefix ='" + mrs.Fields(2) + "' And sno ='" + mrs.Fields(3) + "' And Srl ='" + mrs.Fields(4) + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
'                             'mQty1 = FindValue("Select isnull(sum(abs(Qty)),0) From Stock Where Branch ='HO' And Subtype = 'XS' And YearCode ='" + mrs.Fields(0) + "' And Type = '" + mrs.Fields(1) + "' And Prefix ='" + mrs.Fields(2) + "' And sno ='" + mrs.Fields(3) + "' And Srl ='" + mrs.Fields(4) + "' And CharIndex(xGrade,'" + rsGrade!AltGrade + "')<>0")
'                             If mRit.EOF <> True Then
'                                mQty1 = mRit!Qty
'                                mVal1 = mRit!Amt
'                             End If
'                             mRit.Close
                        '    mrs.MoveNext
                       ' Loop
                    'End If
                    'mrs.Close
                    
                    
                    
                        mQty1 = FindValue("Select isnull(Sum(abs(Qty)),0) as Qty,Isnull(Sum(Abs(Amt)),0) as Amt From stock Where Branch ='HO'  And Subtype = 'IC' And YearCode+Type+Prefix+Sno+Srl In (Select Yearcode+Type+PRefix+Sno+Srl From Addon@D Where Branch  ='HO' And Type in (Select code from doctypes where branch ='HO' And subtype ='XS') and  F094='" + rsLic!LicNO + "')")
                        mVal1 = FindValue("Select isnull(Sum(abs(Amt)),0) as Qty,Isnull(Sum(Abs(Amt)),0) as Amt From stock Where Branch ='HO'  And Subtype = 'IC' And YearCode+Type+Prefix+Sno+Srl In (Select Yearcode+Type+PRefix+Sno+Srl From Addon@D Where Branch  ='HO' And Type in (Select code from doctypes where branch ='HO' And subtype ='XS') and  F094='" + rsLic!LicNO + "')")
                    
                    
                            Dim mstr As String
                             mstr = "Update TempAdvLic set [Exp" + rsGrade!xGrade + "]=isnull([Exp" + rsGrade!xGrade + "],0) + " & mQty1 & "  Where    LicNo='" + rsLic!LicNO + "'"
                             CnnDatabase.Execute mstr
                             
                             mstr = "Update TempAdvLic set [ExpAmt" + rsGrade!xGrade + "]=isnull([ExpAmt" + rsGrade!xGrade + "],0) + " & mVal1 & " Where    LicNo='" + rsLic!LicNO + "'"
                             CnnDatabase.Execute mstr
                     
                    
                        mItemCode = FindValue("Select IsNull(Code,'') from AdvLicProd where FileNo='" + rsLic!FileNo + "' And xGrade='" + rsGrade!xGrade + "'")
                        If UCase(mItemCode) = "SSPW" Then
                            CnnDatabase.Execute "Update TempAdvLic set [Elg" + rsGrade!xGrade + "]=[App" + rsGrade!xGrade + "]+ Round([App" + rsGrade!xGrade + "]*20/100,0)  where LicNo='" + rsLic!LicNO + "'"
                            CnnDatabase.Execute "Update TempAdvLic set [ElgAmt" + rsGrade!xGrade + "]=[AppAmt" + rsGrade!xGrade + "]+ Round([AppAmt" + rsGrade!xGrade + "]*20/100,0)  where LicNo='" + rsLic!LicNO + "'"
                        Else
                            CnnDatabase.Execute "Update TempAdvLic set [Elg" + rsGrade!xGrade + "]=[App" + rsGrade!xGrade + "]+Round([App" + rsGrade!xGrade + "]*35/100,0) where LicNo='" + rsLic!LicNO + "'"
                            'CnnDatabase.Execute "Update TempAdvLic set [ElgAmt" + rsGrade!xGrade + "]=[AppAmt" + rsGrade!xGrade + "]+Round([AppAmt" + rsGrade!xGrade + "]*35/100,0) where LicNo='" + rsLic!LicNO + "'"
                            CnnDatabase.Execute "Update TempAdvLic set [ElgAmt" + rsGrade!xGrade + "]=Round([AppAmt" + rsGrade!xGrade + "]*86.95/100,0) where LicNo='" + rsLic!LicNO + "'"
                        End If
                    
                    Dim mQty2 As Double, mVal2 As Double
                    mQty2 = 0: mVal2 = 0
                            
'                    mrs.Open " Select YearCode,Type,Prefix,Sno,Srl from Addon@D Where Branch  ='HO' And Type in (Select code from doctypes where branch ='HO' And subtype ='IC') and  F094='" + rsLic!LicNO + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
'                    If mrs.EOF <> True Then
'                        Do While mrs.EOF <> True
'                            'mQty2 = FindValue("Select isnull(sum(abs(Qty2)),0) From Stock Where Branch ='HO' And Subtype = 'IC' And YearCode ='" + mrs.Fields(0) + "' And Type = '" + mrs.Fields(1) + "' And Prefix ='" + mrs.Fields(2) + "' And sno ='" + mrs.Fields(3) + "' And Srl ='" + mrs.Fields(4) + "' And CharIndex(xGrade,'" + rsGrade!AltGrade + "')<>0")
'                            'Dim mstr As String
'                             'mRit.Open "Select isnull(Sum(abs(Qty)),0) as Qty,Isnull(Sum(Abs(Amt)),0) as Amt From stock Where Branch ='HO' And Left(Authorise,1) = 'A' And Subtype = 'IC' And YearCode ='" + mrs.Fields(0) + "' And Type = '" + mrs.Fields(1) + "' And Prefix ='" + mrs.Fields(2) + "' And sno ='" + mrs.Fields(3) + "' And Srl ='" + mrs.Fields(4) + "' And CharIndex(xGrade,'" + rsGrade!AltGrade + "')<>0", CnnDatabase, adOpenDynamic, adLockReadOnly
'                             mRit.Open "Select isnull(Sum(abs(Qty)),0) as Qty,Isnull(Sum(Abs(Amt)),0) as Amt From stock Where Branch ='HO'  And Subtype = 'IC' And YearCode ='" + mrs.Fields(0) + "' And Type = '" + mrs.Fields(1) + "' And Prefix ='" + mrs.Fields(2) + "' And sno ='" + mrs.Fields(3) + "' And Srl ='" + mrs.Fields(4) + "'", CnnDatabase, adOpenDynamic, adLockReadOnly
'                             If mRit.EOF <> True Then
'                                mQty2 = mRit!Qty
'                                mVal2 = mRit!Amt
'                             End If
'                             mRit.Close
'
'
'                           ' MsgBox " " & mQty2 & ""
'
'                            mrs.MoveNext
'                        Loop
'                    End If
'                    mrs.Close
'                    'CnnDatabase.Execute "Update TempAdvLic set [Imp" + rsGrade!xGrade + "]= IsNull((Select sum(Qty) From Stock Where Subtype = 'IC' And Branch+YearCode+Type+Prefix+Sno+Srl in (Select Branch+YearCode+Type+Prefix+Sno+Srl from Addon@D where F094='" + rsLic!LicNO + "') And CharIndex(xGrade,'" + rsGrade!AltGrade + "')<>0),0) where LicNo='" + rsLic!LicNO + "'"
                    
                        mQty2 = FindValue("Select isnull(Sum(abs(Qty)),0) as Qty,Isnull(Sum(Abs(Amt)),0) as Amt From stock Where Branch ='HO' And Subtype = 'IC' And YearCode+Type+Prefix+Sno+Srl In (Select Yearcode+Type+PRefix+Sno+Srl From Addon@D Where Branch  ='HO' And Type in (Select code from doctypes where branch ='HO' And subtype ='IC') and  F094='" + rsLic!LicNO + "')")
                        mVal2 = FindValue("Select isnull(Sum(abs(Amt)),0) as Qty,Isnull(Sum(Abs(Amt)),0) as Amt From stock Where Branch ='HO'  And Subtype = 'IC' And YearCode+Type+Prefix+Sno+Srl In (Select Yearcode+Type+PRefix+Sno+Srl From Addon@D Where Branch  ='HO' And Type in (Select code from doctypes where branch ='HO' And subtype ='IC') and  F094='" + rsLic!LicNO + "')")
                            
                            mstr = "Update TempAdvLic set [Imp" + rsGrade!xGrade + "]=isnull([Imp" + rsGrade!xGrade + "],0) + " & mQty2 & " Where    LicNo='" + rsLic!LicNO + "'"
                             CnnDatabase.Execute mstr
                             
                             mstr = "Update TempAdvLic set [ImpAmt" + rsGrade!xGrade + "]=isnull([ImpAmt" + rsGrade!xGrade + "],0) + " & mVal2 & " Where    LicNo='" + rsLic!LicNO + "'"
                             CnnDatabase.Execute mstr
                             
                             
                             
                    mstr = "Update TempAdvLic set [Pln" + rsGrade!xGrade + "]=isnull([Pln" + rsGrade!xGrade + "],0) + " & mQty2 & " Where    LicNo='" + rsLic!LicNO + "'"
                    CnnDatabase.Execute mstr
                             
                    mstr = "Update TempAdvLic set [PlnAmt" + rsGrade!xGrade + "]=isnull([PlnAmt" + rsGrade!xGrade + "],0) + " & mVal2 & " Where    LicNo='" + rsLic!LicNO + "'"
                    CnnDatabase.Execute mstr
                             
                    CnnDatabase.Execute "Update TempAdvLic set [Bal" + rsGrade!xGrade + "]=isnull([Elg" + rsGrade!xGrade + "],0)-isnull([Imp" + rsGrade!xGrade + "],0) where LicNo='" + rsLic!LicNO + "'"
                    CnnDatabase.Execute "Update TempAdvLic set [BalAmt" + rsGrade!xGrade + "]=isnull([ElgAmt" + rsGrade!xGrade + "],0)-isnull([ImpAmt" + rsGrade!xGrade + "],0) where LicNo='" + rsLic!LicNO + "'"
                    
                    
                    CnnDatabase.Execute "Update TempAdvLic set [Pln" + rsGrade!xGrade + "]=0  where LicNo='" + rsLic!LicNO + "'"
                    CnnDatabase.Execute "Update TempAdvLic set [PlnAmt" + rsGrade!xGrade + "]=0  where LicNo='" + rsLic!LicNO + "'"
                    
                    CnnDatabase.Execute "Update TempAdvLic set [TotalApp]=[TotalApp]+[App" + rsGrade!xGrade + "]  where LicNo='" + rsLic!LicNO + "'"
                    CnnDatabase.Execute "Update TempAdvLic set [TotalAppAmt]=[TotalAppAmt]+[AppAmt" + rsGrade!xGrade + "]  where LicNo='" + rsLic!LicNO + "'"
                    
                    
                    CnnDatabase.Execute "Update TempAdvLic set [TotalElg]=[TotalElg]+[Elg" + rsGrade!xGrade + "] where LicNo='" + rsLic!LicNO + "'"
                    CnnDatabase.Execute "Update TempAdvLic set [TotalElgAmt]=[TotalElgAmt]+[ElgAmt" + rsGrade!xGrade + "] where LicNo='" + rsLic!LicNO + "'"
                    
                    CnnDatabase.Execute "Update TempAdvLic set [TotalExp]=[TotalExp]+[Exp" + rsGrade!xGrade + "] where LicNo='" + rsLic!LicNO + "'"
                    CnnDatabase.Execute "Update TempAdvLic set [TotalExpAmt]=[TotalExpAmt]+[ExpAmt" + rsGrade!xGrade + "] where LicNo='" + rsLic!LicNO + "'"
                    
                    CnnDatabase.Execute "Update TempAdvLic set [TotalImp]=[TotalImp]+[Imp" + rsGrade!xGrade + "] where LicNo='" + rsLic!LicNO + "'"
                    CnnDatabase.Execute "Update TempAdvLic set [TotalImpAmt]=[TotalImpAmt]+[ImpAmt" + rsGrade!xGrade + "] where LicNo='" + rsLic!LicNO + "'"
                    
                    CnnDatabase.Execute "Update TempAdvLic set [TotalPln]=[TotalPln]+[Pln" + rsGrade!xGrade + "] where LicNo='" + rsLic!LicNO + "'"
                    CnnDatabase.Execute "Update TempAdvLic set [TotalPlnAmt]=[TotalPlnAmt]+[PlnAmt" + rsGrade!xGrade + "] where LicNo='" + rsLic!LicNO + "'"
                    
                    CnnDatabase.Execute "Update TempAdvLic set [TotalBal]=[TotalBal]+[Bal" + rsGrade!xGrade + "] where LicNo='" + rsLic!LicNO + "'"
                    CnnDatabase.Execute "Update TempAdvLic set [TotalBalAmt]=[TotalBalAmt]+[BalAmt" + rsGrade!xGrade + "] where LicNo='" + rsLic!LicNO + "'"
                    
                    rsGrade.MoveNext
                Loop
                rsLic.MoveNext
            Loop
        End If
        
        With wsheet.Rows
            Dim rsTmp As New ADODB.Recordset, my As Integer, mR As Integer, mCode As String
            Dim mRA As Integer, mRI As Integer, mRE As Integer, mRB As Integer, mRP As Integer, mRX As Integer
            rsTmp.CursorLocation = adUseClient
            rsTmp.Open "Select * from TempAdvLic order by LicNo", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
            If rsTmp.EOF = False Then
                mRec = rsTmp.RecordCount
                
                'Licence Heading
                .Cells(2, 2) = "Licence No."
                .Cells(2, 3) = "Lic. Date"
                .Cells(2, 4) = "Expiry Date"
                .Cells(2, 2).Borders.LineStyle = xlContinuous
                .Cells(2, 3).Borders.LineStyle = xlContinuous
                .Cells(2, 3).Borders.LineStyle = xlContinuous
                rsTmp.MoveFirst
                mX = 2
                my = 2
                Do While rsTmp.EOF = False
                    mX = mX + 1
                    .Cells(mX, my) = rsTmp!LicNO
                    .Cells(mX, my + 1) = Format(rsTmp!LicDate, "dd/mm/yyyy")
                    .Cells(mX, my + 2) = Format(rsTmp!LicExpDate, "dd/mm/yyyy")
                    .Cells(mX, my).Borders.LineStyle = xlContinuous
                    .Cells(mX, my + 1).Borders.LineStyle = xlContinuous
                    .Cells(mX, my + 2).Borders.LineStyle = xlContinuous
                    mCode = FindValue("Select Top 1 IsNull(Code,'') from AdvLicProd where FileNo= IsNull((select Top 1 FileNo from AdvLicence where LicNo='" + rsTmp!LicNO + "'),'')")
                    .Cells(mX, my + 3) = IIf(InStr(UCase(mCode), "W") <> 0, "Welded", "Seamless")
                    .Cells(mX, my + 3).Borders.LineStyle = xlContinuous
                    
                    rsTmp.MoveNext
                Loop
                
                mX = mX + 3
                
                mRA = mX
                mRX = mRA + 4 + mRec
                mRE = mRX + 4 + mRec
                mRI = mRE + 4 + mRec
                mRP = mRI + 4 + mRec
                mRB = mRP + 4 + mRec
                
                mX = 2: my = 2
                
                rsTmp.MoveFirst
                Do While rsTmp.EOF = False
                    mR = rsGrade.RecordCount

                    rsGrade.MoveFirst
                    Do While rsGrade.EOF = False
                        'Heading-
                        .Cells(mRA, my) = "Application"
                        .Cells(mRX, my) = "Export"
                        .Cells(mRE, my) = "Elgible Import"
                        .Cells(mRI, my) = "Actual Import"
                        .Cells(mRP, my) = "Planing"
                        .Cells(mRB, my) = "Balance"
                        
                        .Cells(mRA, my).Borders.LineStyle = xlContinuous
                        .Cells(mRX, my).Borders.LineStyle = xlContinuous
                        .Cells(mRE, my).Borders.LineStyle = xlContinuous
                        .Cells(mRI, my).Borders.LineStyle = xlContinuous
                        .Cells(mRP, my).Borders.LineStyle = xlContinuous
                        .Cells(mRB, my).Borders.LineStyle = xlContinuous
                    
'                        .Cells(mRA, mR + 2) = "Value"
'                        .Cells(mRX, mR + 2) = "Value"
'                        .Cells(mRE, mR + 2) = "Value"
'                        .Cells(mRI, mR + 2) = "Value"
'                        .Cells(mRP, mR + 2) = "Value"
'                        .Cells(mRB, mR + 2) = "Value"
                        
                        .Cells(mRA, mR + 2).Borders.LineStyle = xlContinuous
                        .Cells(mRX, mR + 2).Borders.LineStyle = xlContinuous
                        .Cells(mRE, mR + 2).Borders.LineStyle = xlContinuous
                        .Cells(mRI, mR + 2).Borders.LineStyle = xlContinuous
                        .Cells(mRP, mR + 2).Borders.LineStyle = xlContinuous
                        .Cells(mRB, mR + 2).Borders.LineStyle = xlContinuous
                    
                        .Cells(mRA + 1, mR + 2) = "Value"
                        .Cells(mRX + 1, mR + 2) = "Value"
                        .Cells(mRE + 1, mR + 2) = "Value"
                        .Cells(mRI + 1, mR + 2) = "Value"
                        .Cells(mRP + 1, mR + 2) = "Value"
                        .Cells(mRB + 1, mR + 2) = "Value"
                        
                        .Cells(8, 3).Borders.LineStyle = xlContinuous
                        .Cells(13, 3).Borders.LineStyle = xlContinuous
                        .Cells(18, 3).Borders.LineStyle = xlContinuous
                        .Cells(23, 3).Borders.LineStyle = xlContinuous
                        .Cells(28, 3).Borders.LineStyle = xlContinuous
                        .Cells(33, 3).Borders.LineStyle = xlContinuous
                        
                        .Cells(mRA + 1, mR + 2).Borders.LineStyle = xlContinuous
                        .Cells(mRX + 1, mR + 2).Borders.LineStyle = xlContinuous
                        .Cells(mRE + 1, mR + 2).Borders.LineStyle = xlContinuous
                        .Cells(mRI + 1, mR + 2).Borders.LineStyle = xlContinuous
                        .Cells(mRP + 1, mR + 2).Borders.LineStyle = xlContinuous
                        .Cells(mRB + 1, mR + 2).Borders.LineStyle = xlContinuous
                    
                        
                        .Cells(mRA + 1, my) = rsGrade!xGrade
                        .Cells(mRX + 1, my) = rsGrade!xGrade
                        .Cells(mRE + 1, my) = rsGrade!xGrade
                        .Cells(mRI + 1, my) = rsGrade!xGrade
                        .Cells(mRP + 1, my) = rsGrade!xGrade
                        .Cells(mRB + 1, my) = rsGrade!xGrade
                        
                        .Cells(mRA + 1, my).Borders.LineStyle = xlContinuous
                        .Cells(mRX + 1, my).Borders.LineStyle = xlContinuous
                        .Cells(mRE + 1, my).Borders.LineStyle = xlContinuous
                        .Cells(mRI + 1, my).Borders.LineStyle = xlContinuous
                        .Cells(mRP + 1, my).Borders.LineStyle = xlContinuous
                        .Cells(mRB + 1, my).Borders.LineStyle = xlContinuous
                    
                        
                        
                        .Cells(mRA + mX, my) = rsTmp("App" + rsGrade!xGrade)
                        .Cells(mRX + mX, my) = rsTmp("Exp" + rsGrade!xGrade)
                        .Cells(mRE + mX, my) = rsTmp("Elg" + rsGrade!xGrade)
                        .Cells(mRI + mX, my) = rsTmp("Imp" + rsGrade!xGrade)
                        
                      '  MsgBox " " & rsTmp("Imp" + rsGrade!xGrade) & ""
                       ' MsgBox " " & my & ""
                       ' MsgBox " " & mRI + mX & ""
                        
                        .Cells(mRP + mX, my) = rsTmp("Pln" + rsGrade!xGrade)
                        .Cells(mRB + mX, my) = rsTmp("Bal" + rsGrade!xGrade)
                        
                        
                        .Cells(mRA + mX, my).Borders.LineStyle = xlContinuous
                        .Cells(mRX + mX, my).Borders.LineStyle = xlContinuous
                        .Cells(mRE + mX, my).Borders.LineStyle = xlContinuous
                        .Cells(mRI + mX, my).Borders.LineStyle = xlContinuous
                        .Cells(mRP + mX, my).Borders.LineStyle = xlContinuous
                        .Cells(mRB + mX, my).Borders.LineStyle = xlContinuous
                    
                        .Cells(mRA + mX, mR + 2) = rsTmp("AppAmt" + rsGrade!xGrade)
                        .Cells(mRX + mX, mR + 2) = rsTmp("ExpAmt" + rsGrade!xGrade)
                        .Cells(mRE + mX, mR + 2) = rsTmp("ElgAmt" + rsGrade!xGrade)
                        .Cells(mRI + mX, mR + 2) = rsTmp("ImpAmt" + rsGrade!xGrade)
                        .Cells(mRP + mX, mR + 2) = rsTmp("PLNAmt" + rsGrade!xGrade)
                        .Cells(mRB + mX, mR + 2) = rsTmp("BalAmt" + rsGrade!xGrade)
                        
                        .Cells(mRA + mX, my + 2).Borders.LineStyle = xlContinuous
                        .Cells(mRX + mX, my + 2).Borders.LineStyle = xlContinuous
                        .Cells(mRE + mX, my + 2).Borders.LineStyle = xlContinuous
                        .Cells(mRI + mX, my + 2).Borders.LineStyle = xlContinuous
                        .Cells(mRP + mX, my + 2).Borders.LineStyle = xlContinuous
                        .Cells(mRB + mX, my + 2).Borders.LineStyle = xlContinuous
                    
                        
                        my = my + 1
                        rsGrade.MoveNext
                    Loop
                    rsTmp.MoveNext
                    mX = mX + 1
                    my = 2
                Loop
            End If
            
        End With
        rsTmp.Close
        rsGrade.Close
    End If
    rsLic.Close
    
    wsheet.Columns("A:Z").AutoFit
    
    
    wsheet.Protect "softlink"
    
    
    On Error Resume Next
    
    
    'Border
    Dim n As Integer
    For n = 1 To 150
        For i = 1 To 100
            If i = 1 Then mstr = "A"
            If i = 2 Then mstr = "B"
            If i = 3 Then mstr = "C"
            If i = 4 Then mstr = "D"
            If i = 5 Then mstr = "E"
            If i = 6 Then mstr = "F"
            If i = 7 Then mstr = "G"
            If i = 8 Then mstr = "H"
            If i = 9 Then mstr = "I"
            If i = 10 Then mstr = "J"
            If i = 11 Then mstr = "K"
            If i = 12 Then mstr = "L"
            If i = 13 Then mstr = "M"
            If i = 14 Then mstr = "N"
            If i = 15 Then mstr = "O"
            If i = 16 Then mstr = "P"
            If i = 17 Then mstr = "Q"
            If i = 18 Then mstr = "R"
            If i = 19 Then mstr = "S"
            If i = 20 Then mstr = "T"
            If i = 21 Then mstr = "U"
            If i = 22 Then mstr = "V"
            If i = 23 Then mstr = "W"
            If i = 24 Then mstr = "X"
            If i = 25 Then mstr = "Y"
            If i = 26 Then mstr = "Z"
            
            If i = 27 Then mstr = "AA"
            If i = 28 Then mstr = "AB"
            If i = 29 Then mstr = "AC"
            If i = 30 Then mstr = "AD"
            If i = 31 Then mstr = "AE"
            If i = 32 Then mstr = "AF"
            If i = 33 Then mstr = "AG"
            If i = 34 Then mstr = "AH"
            If i = 35 Then mstr = "AI"
            If i = 36 Then mstr = "AJ"
            If i = 37 Then mstr = "AK"
            If i = 38 Then mstr = "AL"
            If i = 39 Then mstr = "AM"
            If i = 40 Then mstr = "AN"
            If i = 41 Then mstr = "AO"
            If i = 42 Then mstr = "AP"
            If i = 43 Then mstr = "AQ"
            If i = 44 Then mstr = "AR"
            If i = 45 Then mstr = "AS"
            If i = 46 Then mstr = "AT"
            If i = 47 Then mstr = "AU"
            If i = 48 Then mstr = "AV"
            If i = 49 Then mstr = "AW"
            If i = 50 Then mstr = "AX"
            If i = 51 Then mstr = "AY"
            If i = 52 Then mstr = "AZ"
            
            If mstr <> "" Then
                If wsheet.Columns.Cells(n, i) <> "" Then
                    wsheet.Range(mstr + CStr(n) + ":" + mstr + CStr(n)).BorderAround 1, xlThin
                End If
            End If
        Next
    Next
    
    Set rsFind = Nothing
    Set rsTmp = Nothing
    Set rsGrade = Nothing
    Set rsLic = Nothing
    
    'Advance Licence Detail Report
    Dim rsData As New ADODB.Recordset
    rsData.CursorLocation = adUseClient
    rsData.Open "Select Top 1 * from AdvLicence where Licno in (" + mLicNo + ") order by Licno", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsData.EOF = False Then
        Dim rsSales As New ADODB.Recordset
        Set wsheet = workbook.Sheets(2)
        workbook.Sheets(2).Name = "Detail Report"
        With wsheet.Rows
            Dim mGrade As String, mQty As Double
            rsSales.CursorLocation = adUseClient
            rsSales.Open "Select qty,xGrade from AdvLicProd where FileNo='" + rsData!FileNo + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
            If rsSales.EOF = False Then
                rsSales.MoveFirst
                Do While rsSales.EOF = False
                    mGrade = mGrade + rsSales!xGrade
                    mQty = mQty + rsSales!Qty
                    rsSales.MoveNext
                Loop
            End If
            rsSales.Close
            
            .Cells(2, 2) = "Advance Licence No."
            .Cells(2, 5) = rsData!LicNO
            
            .Cells(3, 2) = "Advance Licence Date"
            .Cells(3, 5) = Format(rsData!LicDate, "dd/mm/yyyy")
            
            .Cells(4, 2) = "Advance Licence Expiry  Date"
            .Cells(4, 5) = Format(rsData!LicExpDate, "dd/mm/yyyy")
            
            .Cells(5, 2) = "Advance Licence Garde"
            .Cells(5, 5) = mGrade
            
            .Cells(6, 2) = "Advance Licence Qty"
            .Cells(6, 5) = mQty
            'wsheet.Range("B2:E6").BorderAround 1, xlThin
                        
                        
            .Cells(9, 2) = "Sales Invoice Detail"
            .Cells(10, 2) = "Inv No."
            .Cells(10, 3) = "Inv Date"
            .Cells(10, 4) = "Party Name"
            .Cells(10, 5) = "Grade"
            .Cells(10, 6) = "Qty"
            .Cells(10, 7) = "Amount"
            
            i = 10
            
            rsSales.CursorLocation = adUseClient
            rsSales.Open "Select DocDate,YearCode,Prefix,Sno,Srl,Type,xGrade,Qty,Amt,Party From Stock Where Branch='HO' And Subtype = 'XS' And YearCode+Type+Prefix+Sno+Srl in (Select YearCode+Type+Prefix+Sno+Srl from Addon@D where Branch ='HO' And F094='" + rsData!LicNO + "')", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
            'rsSales.Open "Select DocDate,YearCode,Prefix,Sno,Srl,Type,xGrade,Qty,Amt,Party From Stock Where Subtype = 'XS' And YearCode+Type+Prefix+Sno+Srl in (Select YearCode+Type+Prefix+Sno+Srl from Addonxs where F152='" + rsData!LicNO + "')", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
            If rsSales.EOF = False Then
                rsSales.MoveFirst
                Do While rsSales.EOF = False
                    i = i + 1
                    .Cells(i, 2) = rsSales!Srl
                    .Cells(i, 3) = Format(rsSales!DocDate, "dd/mm/yyyy")
                    .Cells(i, 4) = FindValue("Select IsNull(Name,'') From Master where Code=" + rsSales!Party)
                    .Cells(i, 5) = rsSales!xGrade
                    .Cells(i, 6) = Format(Abs(rsSales!Qty), "###########0.000")
                    .Cells(i, 7) = Format(Abs(rsSales!Amt), "###########0.00")
                    rsSales.MoveNext
                Loop
            End If
            rsSales.Close
            
            i = i + 3
            
            mX = i
            
            .Cells(i, 2) = "Purchase Bill Detail"
            .Cells(i + 1, 2) = "Bill No."
                       
            .Cells(i + 1, 3) = "Bill Date"
            .Cells(i + 1, 4) = "Party Name"
            .Cells(i + 1, 5) = "Grade"
            .Cells(i + 1, 6) = "Qty"
            .Cells(i + 1, 7) = "Amount"
            
            i = i + 1
            rsSales.CursorLocation = adUseClient
            'rsSales.Open "Select Branch,DocDate,YearCode,Prefix,Sno,Srl,Type,xGrade,Qty,Amt,Party From Stock Where YearCode+Type+Prefix+Srl in (Select YearCode+Type+Prefix+Srl from ImportDet where AdvLic='" + rsData!LicNO + "')", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
            rsSales.Open "Select Branch,DocDate,YearCode,Prefix,Sno,Srl,Type,xGrade,Qty,Amt,Party From Stock Where Branch='HO' And Subtype = 'IC' And YearCode+Type+Prefix+Sno+Srl in (Select YearCode+Type+Prefix+Sno+Srl from Addon@D where Branch ='HO' And F094='" + rsData!LicNO + "')", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
            If rsSales.EOF = False Then
                rsSales.MoveFirst
                Do While rsSales.EOF = False
                    i = i + 1
                    .Cells(i, 2) = rsSales!Srl
                    .Cells(i, 3) = Format(rsSales!DocDate, "dd/mm/yyyy")
                    .Cells(i, 4) = FindValue("Select IsNull(Name,'') From Master where Code=" + rsSales!Party)
                    .Cells(i, 5) = rsSales!xGrade
                    .Cells(i, 6) = Format(Abs(rsSales!Qty), "###########0.000")
                    .Cells(i, 7) = Format(Abs(rsSales!Amt), "###########0.00")
                    rsSales.MoveNext
                Loop
            End If
            rsSales.Close
        End With
    End If
    rsData.Close
    
    'Border
    For n = 1 To 1500
        For i = 1 To 10
            If i = 1 Then mstr = "A"
            If i = 2 Then mstr = "B"
            If i = 3 Then mstr = "C"
            If i = 4 Then mstr = "D"
            If i = 5 Then mstr = "E"
            If i = 6 Then mstr = "F"
            If i = 7 Then mstr = "G"
            If i = 8 Then mstr = "H"
            If i = 9 Then mstr = "I"
            If i = 10 Then mstr = "J"
            
            If mstr <> "" Then
                If wsheet.Columns.Cells(n, i) <> "" Then
                    wsheet.Range(mstr + CStr(n) + ":" + mstr + CStr(n)).BorderAround 1, xlThin
                End If
            End If
        Next
    Next
    
    wsheet.Columns("A:Z").AutoFit
    
    wsheet.Protect "softlink"
    
    Excel.Visible = True
    
    Me.MousePointer = vbDefault
    
    CnnDatabase.Close
    Unload Me
End Sub

Private Sub cmdSelect1_Click()
    SelectAll ListAdvLic
End Sub

Private Sub Form_Load()
    CnnDatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb"
    Dim mdatabase As String
    Dim msqlserver As String
    Dim msoftware As String
    With rsFind
        .CursorLocation = adUseClient
        .Open "select * from sqlserver", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        If rsFind.EOF = False Then
            mdatabase = !DatabaseName
            msqlserver = !Servername
            msoftware = !Software
            gBranch = !Branch
            gnTfatset = !nTfatSet
        End If
        .Close
    End With
    CnnDatabase.Close
    Dim mconnstr As String
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;Password=;server=" + msqlserver + ";Initial Catalog=" + mdatabase
    CnnDatabase.ConnectionString = mconnstr
    CnnDatabase.Open
    
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select LicNo From AdvLicence order by LicNo", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                ListAdvLic.AddItem !LicNO
                rsFind.MoveNext
            Loop
        End If
        .Close
    End With
    'txtDate.Value = Date
End Sub

Private Function SelectAll(mLstBox As ListBox)
    If mLstBox.ListCount > 0 Then
        mLstBox.ListIndex = 0
        If mLstBox.Selected(0) = True Then
            For i = 0 To mLstBox.ListCount - 1
                mLstBox.Selected(i) = False
            Next
        Else
            For i = 0 To mLstBox.ListCount - 1
                mLstBox.Selected(i) = True
            Next
        End If
    End If
End Function

Private Function FindValue(ByVal mSqlStr As String)
    Dim rs As New ADODB.Recordset
    FindValue = ""
    rs.CursorLocation = adUseClient
    rs.Open mSqlStr, CnnDatabase, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then FindValue = rs.Fields(0)
    If IsNull(FindValue) = True Then FindValue = ""
    rs.Close
End Function

Private Function ReadFile(ByVal xFile As String) As String
    ReadFile = ""
    Dim MyChar
    MyChar = ""
    'On Error GoTo mfilenotfound
    Open xFile For Input As #1  ' Open file.
    Do While Not EOF(1)   ' Loop until end of file.
       MyChar = Input(1, #1)   ' Get one character.
       ReadFile = ReadFile + MyChar
       'Debug.Print MyChar   ' Print to the Immediate window.
    Loop
    Close #1   ' Close file.
End Function
