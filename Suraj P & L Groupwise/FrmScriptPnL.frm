VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{E644C91B-78F7-4D86-8316-181A41A236A9}#1.0#0"; "XPButton.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form FrmScriptPnL 
   ClientHeight    =   7065
   ClientLeft      =   120
   ClientTop       =   420
   ClientWidth     =   7125
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   Picture         =   "FrmScriptPnL.frx":0000
   ScaleHeight     =   7065
   ScaleWidth      =   7125
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox CmbCode 
      Height          =   315
      Left            =   1560
      TabIndex        =   9
      Text            =   "Combo1"
      Top             =   -720
      Visible         =   0   'False
      Width           =   5775
   End
   Begin MSComCtl2.DTPicker FromDate 
      Height          =   375
      Left            =   1560
      TabIndex        =   5
      Top             =   2280
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   661
      _Version        =   393216
      Format          =   110624769
      CurrentDate     =   42427
   End
   Begin ProjetXPButton.XPButton CmdGenerate 
      Height          =   375
      Left            =   5280
      TabIndex        =   4
      Top             =   6480
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      Caption         =   "Generate"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.TextBox TxtDataBase 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   1560
      TabIndex        =   2
      Top             =   1680
      Width           =   2175
   End
   Begin VB.TextBox TxtServer 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   1560
      TabIndex        =   1
      Top             =   1200
      Width           =   2175
   End
   Begin MSComCtl2.DTPicker ToDate 
      Height          =   375
      Left            =   3840
      TabIndex        =   6
      Top             =   2280
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   661
      _Version        =   393216
      Format          =   110624769
      CurrentDate     =   42427
   End
   Begin ProjetXPButton.XPButton cmdgroupselect 
      Height          =   375
      Left            =   5520
      TabIndex        =   11
      Top             =   5760
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   661
      Caption         =   "&Select All"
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
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridgroup 
      Height          =   2655
      Left            =   1560
      TabIndex        =   12
      Top             =   3000
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   4683
      _Version        =   393216
      BackColorBkg    =   -2147483634
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Image ImageSelect 
      Height          =   480
      Left            =   0
      Picture         =   "FrmScriptPnL.frx":AAB5
      Top             =   7200
      Width           =   480
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Group Selection"
      Height          =   255
      Left            =   240
      TabIndex        =   10
      Top             =   3000
      Width           =   1215
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "To Date"
      Height          =   255
      Left            =   3000
      TabIndex        =   8
      Top             =   2280
      Width           =   1215
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "From Date"
      Height          =   255
      Left            =   240
      TabIndex        =   7
      Top             =   2280
      Width           =   1215
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "DataBase Name"
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   1680
      Width           =   1335
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Server Name"
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   1200
      Width           =   1095
   End
   Begin VB.Image Image2 
      Height          =   450
      Left            =   1680
      Picture         =   "FrmScriptPnL.frx":B8F7
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image1 
      Height          =   645
      Left            =   240
      Picture         =   "FrmScriptPnL.frx":FEB0
      Top             =   120
      Width           =   1500
   End
End
Attribute VB_Name = "FrmScriptPnL"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public mConn As New ADODB.Connection
Public mRs As New ADODB.Recordset, mRs1 As New ADODB.Recordset
Dim oExcel As Excel.Application
Dim oBook  As Workbook
Dim oSheet As Worksheet
Public Lcount As Integer
Dim xGrpCode As String
Private Sub CmdGenerate_Click()
Dim SqlString As String
Dim mCount As Integer, mRows As Integer, mCols As Integer
If CmbCode.Text = "" Then
    MsgBox "Script Not selected", vbOKOnly + vbInformation
    Exit Sub
End If

Set oExcel = CreateObject("Excel.Application")
'oExcel.Visible = True
Set oBook = oExcel.Workbooks.Add
'Add data to cells of the first worksheet in the new workbook
Set oSheet = oBook.Worksheets(1)
mCount = 0
  
'xGrpCode = "'" + Mid(CmbCode.Text, 1, InStr(1, CmbCode.Text, "-") - 1) + "'"
groupcollect

If FindValue("SELECT name FROM SYSOBJECTS WHERE name='xTempStock'") <> "" Then mConn.Execute "DROP TABLE xTempStock"
If FindValue("SELECT name FROM SYSOBJECTS WHERE name='Abc'") <> "" Then mConn.Execute "DROP TABLE Abc"

mConn.Execute "SELECT * INTO xTempStock from Stock WHERE code in (Select Code From Itemmaster Where grp in (" & xGrpCode & ")) "

SqlString = " select Distinct Itemmaster.grp,xtempStock.Code,dateadd(d,-1,'" + Format(FromDate.Value, "DD-MMM-YYYY") + "') as Docdate, (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)*"
SqlString = SqlString + " (Select top 1 rate From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0 And Qty>0 Order by DocDate desc,Touchvalue Desc)  AS OpeningAmt, "
SqlString = SqlString + " (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0) AS OpeningQty, "
SqlString = SqlString + " 0  AS PurchaseAmt,  0  AS PurchaseQty, 0 AS SalesAmt, 0  AS SalesQty,0  as [Gross Profit Amt], (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)"
SqlString = SqlString + "   AS ClosingQty, (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)*"
SqlString = SqlString + "(select top 1 rate  From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0 And Qty>0 Order by DocDate desc,Touchvalue Desc)  AS ClosingAmt  from xTempStock"
SqlString = SqlString + " INNER JOIN ItemMaster ON ItemMaster.Code = xTempStock.Code INNER JOIN  ItemDetail itemrates ON itemrates.code = xTempStock.code  where  "
SqlString = SqlString + " xTempStock.code in (Select Code From Itemmaster Where grp in (" & xGrpCode & ")) "
'SqlString = SqlString + " And xTempStock.Code ='500039'"

SqlString = SqlString + " Union All select Itemmaster.grp,xtempstock.code, xtempstock.Docdate,"
SqlString = SqlString + " 0  AS OpeningAmt,"
SqlString = SqlString + " 0 AS OpeningQty,"
SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or xTempStock.subtype = 'RP' OR xTempStock.subtype = 'NP') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty>0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * rate, 2) ELSE 0 END)  AS PurchaseAmt,"
SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or xTempStock.subtype = 'RP' OR xTempStock.subtype = 'NP') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty>0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty , 2) ELSE 0 END)  AS PurchaseQty,"
SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or  xTempStock.subtype = 'RS' OR xTempStock.subtype = 'NS') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty<0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * - 1 * rate, 2) ELSE 0 END)  AS SalesAmt,"
SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or  xTempStock.subtype = 'RS' OR xTempStock.subtype = 'NS') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty<0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * - 1 , 2) ELSE 0 END)  AS SalesQty,0  as [Gross Profit Amt],"
SqlString = SqlString + " (CASE WHEN notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A'  THEN round(qty , 2) ELSE 0 END)  AS ClosingQty,"
SqlString = SqlString + " (CASE WHEN notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A'  THEN round(qty * itemrates.fiforate, 2) ELSE 0 END)  AS ClosingAmt"
SqlString = SqlString + "  from xTempStock INNER JOIN ItemMaster ON ItemMaster.Code = xTempStock.Code INNER JOIN  ItemDetail itemrates ON itemrates.code = xTempStock.code  Where xTempStock.code in   (Select Code From Itemmaster Where grp in (" & xGrpCode & "))  And Docdate between  '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' "
'SqlString = SqlString + " And xTempStock.Code ='500039'"
SqlString = SqlString + " order by 1,2,3"

mRs.Open SqlString, mConn, adOpenStatic, adLockReadOnly

If FindValue("SELECT name FROM SYSOBJECTS WHERE name='xTempGroup'") <> "" Then mConn.Execute "DROP TABLE xTempGroup"

SqlString = "Select * into xTempGroup From (Select  Distinct xtempstock.code,dateadd(d,-1,'" + Format(FromDate.Value, "DD-MMM-YYYY") + "') as Docdate,  (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)*"
SqlString = SqlString + " (Select Top 1 Rate From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0 And Qty>0 Order by DocDate desc,Touchvalue Desc)  AS OpeningAmt, "
SqlString = SqlString + " (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0) AS OpeningQty, "
SqlString = SqlString + " 0  AS PurchaseAmt,  0  AS PurchaseQty, 0 AS SalesAmt, 0  AS SalesQty,0  as [Gross Profit Amt], (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)"
SqlString = SqlString + "   AS ClosingQty, (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)*"
SqlString = SqlString + "(select top 1 rate  From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0 And Qty>0 Order by DocDate desc,Touchvalue Desc)  AS ClosingAmt  from xTempStock"
SqlString = SqlString + " INNER JOIN ItemMaster ON ItemMaster.Code = xTempStock.Code INNER JOIN  ItemDetail itemrates ON itemrates.code = xTempStock.code  where "
SqlString = SqlString + " xTempStock.code in (Select Code From Itemmaster Where grp in (" & xGrpCode & ")) "

SqlString = SqlString + "  Union All Select xtempstock.code, xtempstock.Docdate,"
SqlString = SqlString + " 0  AS OpeningAmt,"
SqlString = SqlString + " 0 AS OpeningQty,"
SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or xTempStock.subtype = 'RP' OR xTempStock.subtype = 'NP') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty>0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * rate, 2) ELSE 0 END)  AS PurchaseAmt,"
SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or xTempStock.subtype = 'RP' OR xTempStock.subtype = 'NP') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty>0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty , 2) ELSE 0 END)  AS PurchaseQty,"
SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or  xTempStock.subtype = 'RS' OR xTempStock.subtype = 'NS') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty<0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * - 1 * rate, 2) ELSE 0 END)  AS SalesAmt,"
SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or  xTempStock.subtype = 'RS' OR xTempStock.subtype = 'NS') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty<0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * - 1 , 2) ELSE 0 END)  AS SalesQty,0 as [Gross Profit Amt],"
SqlString = SqlString + " (CASE WHEN notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' THEN round(abs(qty) , 2) ELSE 0 END)  AS ClosingQty,"
SqlString = SqlString + " (CASE WHEN notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' THEN round(abs(qty) * itemrates.fiforate, 2) ELSE 0 END)  AS ClosingAmt"
SqlString = SqlString + "  from xTempStock INNER JOIN ItemMaster ON ItemMaster.Code = xTempStock.Code INNER JOIN  ItemDetail itemrates ON itemrates.code = xTempStock.code  where xTempStock.code in (Select Code From Itemmaster Where grp in (" & xGrpCode & "))  And Docdate between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And  '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' ) as a    "

mConn.Execute SqlString
'mRs1.Open " select distinct productgroup from xTempGroup", mConn, adOpenStatic, adLockReadOnly
mRows = 3
y = 3
Dim mSalesamt As Double
If FindValue("Select isnull(Name,'') From sysobjects where Name = 'TmpProfit'") <> "" Then
    mConn.Execute "Drop table tmpProfit"
End If
mConn.Execute "Create Table tmpProfit (Code varchar(100),Name varchar(254),Qty Money,Rate Money,Amt Money,Profit Money)"
   Dim mPQty As Double, mNetamt As Double, mICode As String, mProfit As Double
    y = y + 4
    Dim i As Integer
    i = 1
    Do While mRs.EOF <> True
            If FindValue("Select isnull(Column_Name,'') From INFORMATION_SCHEMA.COLUMNS Where Table_Name ='xTempGroup' And Column_Name = 'Pending'") = "" Then
                mConn.Execute "Alter Table xTempGroup Add Pending Money"
                mConn.Execute "Update xTempGroup Set Pending = Case When PurchaseQty + abs(SalesQty) = 0 then OpeningQty Else PurchaseQty End"
            End If
            
'            If mRs!Code = "019585" Then
'                MsgBox " OK", vbOKOnly + vbInformation
'            End If
            If mICode <> mRs!Code Then
                If mICode <> "" Then
                    Dim mRecordset As New ADODB.Recordset, mClAmt As Double, mClQty As Double
                    If FindValue("Select isnull(Column_Name,'') From INFORMATION_SCHEMA.COLUMNS Where Table_Name ='xTempGroup' And Column_Name = 'NetProfit'") = "" Then
                                         mConn.Execute "Alter Table xTempGroup Add NetProfit Money"
                    End If
                    mstr = "Select Sum(isnull(Pending,0)) as Pending, Sum(isnull(Pending,0))*isnull((Select Top  1 Fiforate from Itemdetail Where Code = '" + mICode + "'),0) as A from xtempgroup Where pending > 0 and Code ='" + mICode + "'"
                    mRecordset.Open mstr, mConn, adOpenDynamic, adLockReadOnly
                    If mRecordset.EOF <> True Then
                        mClAmt = IIf(IsNull(mRecordset.Fields(1)) = True, 0, mRecordset.Fields(1))
                        mClQty = IIf(IsNull(mRecordset.Fields(0)) = True, 0, mRecordset.Fields(0))
                    '    mProfit = IIf(IsNull(mRecordset.Fields(2)) = True, 0, mRecordset.Fields(2))
                    End If
                    mRecordset.Close
                    mProfit = FindValue("Select sum(isnull(Netprofit,0)) From xtempgroup Where code ='" + mICode + "'")
                    Dim miName As String
                    miName = FindValue("Select name from itemmaster where code = '" + mICode + "'")
                    mstr = "Insert into TmpProfit (Code ,Name,Qty ,Rate,Amt,Profit) values  ('" + mICode + "','" + miName + "'," & mClQty & "," & Val(IIf(Val(mClAmt) = 0, 1, mClAmt) / IIf(Val(mClQty) = 0, 1, mClQty)) & "," & mClAmt & "," & mProfit & ")"
                    mConn.Execute mstr
                End If
                mICode = mRs!Code
                mPQty = 0
                mNetamt = 0
                mProfit = 0
                mSalesamt = 0
            End If
           
           'For X = 0 To mRs.RecordCount
                If mRs.EOF <> True Then
                        Dim mTQty As Double
                        'For mCols = 0 To 12
                            'If mCols = 9 Then
                                If Val(mRs.Fields("SalesQty")) <> 0 Then
                                    'Dim mStr As String
                                   If FindValue("Select isnull(Column_Name,'') From INFORMATION_SCHEMA.COLUMNS Where Table_Name ='xTempGroup' And Column_Name = 'Pending'") = "" Then
                                        mConn.Execute "Alter Table xTempGroup Add Pending Money"
                                        mConn.Execute "Update xTempGroup Set Pending = Case When PurchaseQty + abs(SalesQty) = 0 then OpeningQty Else PurchaseQty End"
                                   End If
                                   mTQty = mRs.Fields("SalesQty")
                                   mSalesamt = mRs!SalesAmt
                                   mstr = "Select * From xTempGroup Where Code='" + mICode + "' And (cast(PurchaseQty as Money) <>0 or cast(OpeningQty as Money)<>0) and Docdate <='" & Format(mRs.Fields(2), "DD-MMM-YYYY") & "' and Pending>0 Order By Docdate"
                                   Dim Abc As New ADODB.Recordset
                                   Abc.Open mstr, mConn, adOpenDynamic, adLockReadOnly
                                   If Abc.RecordCount <> 0 Then
                                    Abc.MoveFirst
                                        Do While Abc.EOF <> True
                                            If Val(mTQty) >= Val(Abc.Fields("Pending")) Then
                                                mPQty = Val(Abc.Fields("Pending"))
                                                    If Val(Abc.Fields("Pending")) <> Val(Abc.Fields("PurchaseQty")) And Val(Abc.Fields("PurchaseAmt")) <> 0 Then
                                                        Dim mRit As String
                                                        mRit = Val(Abc.Fields("PurchaseAmt")) / IIf(Abc!PurchaseQty = 0, 1, Val(Abc.Fields("PurchaseQty")))
                                                        mNetamt = mNetamt + Round(Val(Abc.Fields("Pending")) * Val(mRit), 2)
                                                        mNetamt = mNetamt + IIf(Val(Abc.Fields("PurchaseAmt")) = 0, Val(Abc.Fields("OpeningAmt")), 0)
                                                    ElseIf Val(Abc.Fields("Pending")) = Val(Abc.Fields("PurchaseQty")) And Val(Abc.Fields("PurchaseAmt")) <> 0 Then
                                                        mRit = Val(Abc.Fields("PurchaseAmt")) / IIf(Abc!PurchaseQty = 0, 1, Val(Abc.Fields("PurchaseQty")))
                                                        mNetamt = mNetamt + Round(Val(Abc.Fields("Pending")) * Val(mRit), 2)
                                                        mNetamt = mNetamt + IIf(Val(Abc.Fields("PurchaseAmt")) = 0, Val(Abc.Fields("OpeningAmt")), 0)
                                                    ElseIf Val(Abc.Fields("PurchaseAmt")) = 0 Then
                                                        mRit = Val(Abc.Fields("OpeningAmt")) / IIf(Abc!OpeningQty = 0, 1, Val(Abc.Fields("OpeningQty")))
                                                        mNetamt = Round(Val(Abc.Fields("Pending")) * Val(mRit), 2)
                                                    End If
                                                    mConn.Execute "Update xTempGroup Set Pending = Pending-" & mPQty & " Where Code='" + mICode + "' And Docdate ='" + Format(Abc.Fields(1), "DD-MMM-YYYY") + "' And PurchaseAmt = " & Abc!PurchaseAmt & " And SalesQty = 0"
'                                                    If FindValue("Select isnull(Column_Name,'') From INFORMATION_SCHEMA.COLUMNS Where Table_Name ='xTempGroup' And Column_Name = 'NetProfit'") = "" Then
'                                                         mConn.Execute "Alter Table xTempGroup Add NetProfit Money"
'                                                         If mSalesamt <> 0 Then
'                                                         mConn.Execute "Update xTempGroup Set NetProfit = isnull(NetProfit,0)+" & IIf(Val(mRs!SalesAmt) = 0, 0, Val(mRs!SalesAmt) - Val(mNetamt)) & " Where Code='" + mICode + "' And Docdate ='" + Format(mRs.Fields(2), "DD-MMM-YYYY") + "'  And SalesQty = " & mRs!SalesQty & ""
'                                                    Else
'                                                         mConn.Execute "Update xTempGroup Set NetProfit = isnull(NetProfit,0)+" & IIf(Val(mRs!SalesAmt) = 0, 0, Val(mRs!SalesAmt) - Val(mNetamt)) & " Where Code='" + mICode + "' And Docdate ='" + Format(mRs.Fields(2), "DD-MMM-YYYY") + "'  And SalesQty = " & mRs!SalesQty & ""
'                                                    End If
'                                                    If FindValue("Select isnull(Column_Name,'') From INFORMATION_SCHEMA.COLUMNS Where Table_Name ='xTempGroup' And Column_Name = 'NetProfit'") = "" Then
'                                                         mConn.Execute "Alter Table xTempGroup Add NetProfit Money"
'                                                         mConn.Execute "Update xTempGroup Set NetProfit = isnull(NetProfit,0)+" & IIf(Val(mSalesamt) = 0, 0, Val(mSalesamt) - Val(mNetamt)) & " Where Code='" + mICode + "' And Docdate ='" + Format(mRs.Fields(2), "DD-MMM-YYYY") + "'  And SalesQty = " & mRs!SalesQty & " "
'                                                    Else
'                                                         mConn.Execute "Update xTempGroup Set NetProfit = isnull(NetProfit,0)+" & IIf(Val(mSalesamt) = 0, 0, Val(mSalesamt) - Val(mNetamt)) & " Where Code = '" + mICode + "' Docdate ='" + Format(mRs.Fields(2), "DD-MMM-YYYY") + "'  And SalesQty = " & mRs!SalesQty & ""
'                                                    End If
                                                    mTQty = mTQty - mPQty
                                                    mSalesamt = mSalesamt - mNetamt
                                                    If Val(mRs.Fields("SalesQty")) <= Val(Abc.Fields("Pending")) Then
                                                            Abc.MoveLast
                                                    End If
                                            ElseIf Val(mTQty) < Val(Abc.Fields("Pending")) Then
                                                mPQty = Val(Abc.Fields("Pending")) - Val(mTQty)
                                                Dim mP As Double
                                                mP = Val(Abc.Fields("Pending")) - Val(mPQty)
                                                Dim a As String
                                                    If Val(Abc.Fields("PurchaseAmt")) <> 0 Then
                                                       mRit = Val(Abc.Fields("PurchaseAmt")) / IIf(Abc!PurchaseQty = 0, 1, Val(Abc.Fields("PurchaseQty")))
                                                       If mNetamt <> 0 Then
                                                            mNetamt = mNetamt + Round(Val(mTQty) * Val(mRit), 2)
                                                       Else
                                                            mNetamt = Round(Val(mRs.Fields("SalesQty")) * Val(mRit), 2)
                                                       End If
                                                    Else
                                                        mNetamt = IIf(Val(Abc.Fields("PurchaseAmt")) = 0, Abs(Val(mRs.Fields("SalesQty"))) * Val(Abc.Fields("OpeningAmt")) / Val(Abc.Fields("OpeningQty")), 0)
                                                    End If
                                                    mConn.Execute "Update xTempGroup Set Pending  = Pending-" & mP & " Where Code='" + mICode + "' And Docdate ='" + Format(Abc.Fields(1), "DD-MMM-YYYY") + "'  And PurchaseAmt = " & Abc!PurchaseAmt & "  And SalesQty = 0"
                                                    mTQty = mTQty - mP
                                                    mSalesamt = mSalesamt - mNetamt
'                                                    If FindValue("Select isnull(Column_Name,'') From INFORMATION_SCHEMA.COLUMNS Where Table_Name ='xTempGroup' And Column_Name = 'NetProfit'") = "" Then
'                                                         mConn.Execute "Alter Table xTempGroup Add NetProfit Money"
'                                                         mConn.Execute "Update xTempGroup Set NetProfit = isnull(NetProfit,0)+" & IIf(Val(mSalesamt) = 0, 0, Val(mSalesamt)) & " Where Code='" + mICode + "' And Docdate ='" + Format(mRs.Fields(2), "DD-MMM-YYYY") + "'  And SalesQty = " & mRs!SalesQty & " "
'                                                    Else
'                                                         mConn.Execute "Update xTempGroup Set NetProfit = isnull(NetProfit,0)+" & IIf(Val(mSalesamt) = 0, 0, Val(mSalesamt)) & " Where Code = '" + mICode + "' and  Docdate ='" + Format(mRs.Fields(2), "DD-MMM-YYYY") + "'  And SalesQty = " & mRs!SalesQty & ""
'                                                    End If
                                                    Abc.MoveLast
                                            End If
                                            i = i + 1
                                            Abc.MoveNext
                                        Loop
                                    End If
                                    Abc.Close
                                Else
                                    'mNetamt = 0
                                End If
                                If Val(mRs!SalesAmt) <> 0 Then
                                    If FindValue("Select isnull(Column_Name,'') From INFORMATION_SCHEMA.COLUMNS Where Table_Name ='xTempGroup' And Column_Name = 'NetProfit'") = "" Then
                                              mConn.Execute "Alter Table xTempGroup Add NetProfit Money"
                                              mConn.Execute "Update xTempGroup Set NetProfit = isnull(NetProfit,0)+" & IIf(Val(mRs!SalesAmt) = 0, 0, Val(mRs!SalesAmt) - Val(mNetamt)) & " Where Code='" + mICode + "' And Docdate ='" + Format(mRs.Fields(2), "DD-MMM-YYYY") + "'  And SalesQty = " & mRs!SalesQty & " And SalesAmt = " & mRs!SalesAmt & ""
                                              mProfit = mProfit + IIf(Val(mRs!SalesAmt) = 0, 0, Val(mRs!SalesAmt) - Val(mNetamt))
                                              mNetamt = 0
                                    Else
                                              mConn.Execute "Update xTempGroup Set NetProfit = isnull(NetProfit,0)+" & IIf(Val(mRs!SalesAmt) = 0, 0, Val(mRs!SalesAmt) - Val(mNetamt)) & " Where Code = '" + mICode + "' and  Docdate ='" + Format(mRs.Fields(2), "DD-MMM-YYYY") + "'  And SalesQty = " & mRs!SalesQty & "  And SalesAmt = " & mRs!SalesAmt & ""
                                              mProfit = mProfit + IIf(Val(mRs!SalesAmt) = 0, 0, Val(mRs!SalesAmt) - Val(mNetamt))
                                              mNetamt = 0
                                    End If
                                End If
                        y = y + 1
                    If mRs.EOF <> True Then
                       mRs.MoveNext
                       'mNetamt = 0
                    End If
                End If
    Loop


            'If mICode <> mRs!Code Then
                If mICode <> "" Then
                  '  Dim mRecordset As New ADODB.Recordset, mClAmt As Double, mClQty As Double
                    If FindValue("Select isnull(Column_Name,'') From INFORMATION_SCHEMA.COLUMNS Where Table_Name ='xTempGroup' And Column_Name = 'NetProfit'") = "" Then
                        mConn.Execute "Alter Table xTempGroup Add NetProfit Money"
                    End If
                    mstr = "Select Sum(isnull(Pending,0)) as Pending, Sum(isnull(Pending,0))*isnull((Select Top  1 Fiforate from Itemdetail Where Code = '" + mICode + "'),0) as A from xtempgroup Where Code ='" + mICode + "'"
                    mRecordset.Open mstr, mConn, adOpenDynamic, adLockReadOnly
                    If mRecordset.EOF <> True Then
                        mClAmt = IIf(IsNull(mRecordset.Fields(1)) = True, 0, mRecordset.Fields(1))
                        mClQty = IIf(IsNull(mRecordset.Fields(0)) = True, 0, mRecordset.Fields(0))
                    End If
                    mRecordset.Close
                    mProfit = FindValue("Select sum(isnull(Netprofit,0)) From xtempgroup Where code ='" + mICode + "'")
                    
                    
                    'Dim miName As String
                    miName = FindValue("Select name from itemmaster where code = '" + mICode + "'")
                    mstr = "Insert into TmpProfit (Code ,Name,Qty ,Rate,Amt,Profit) values  ('" + mICode + "','" + miName + "'," & mClQty & "," & Val(IIf(Val(mClAmt) = 0, 1, mClAmt) / IIf(Val(mClQty) = 0, 1, mClQty)) & "," & mClAmt & "," & mProfit & ")"
                    mConn.Execute mstr
                End If
                'mICode = mRs!Code
                mPQty = 0
                mNetamt = 0
                mProfit = 0
            'End If
           

   
   If UCase(TxtDataBase.Text) = "TFATDEMO" Then
        oSheet.Rows.Cells(2, 1).Formula = "SURAJ ENTERPRSE PVT. LTD."
   ElseIf UCase(TxtDataBase.Text) = "TFATSIPL001" Then
        oSheet.Rows.Cells(2, 1).Formula = "SURAJ IMPEX PVT LTD"
   ElseIf UCase(TxtDataBase.Text) = "TFATDSPL001" Then
        oSheet.Rows.Cells(2, 1).Formula = "DINESH STAINLESS PVT LTD"
   ElseIf UCase(TxtDataBase.Text) = "TFATNMJ001" Then
        oSheet.Rows.Cells(2, 1).Formula = "NISHA MAHESH JAIN"
   End If
    oSheet.Rows.Cells(2, 1).Font.Size = 11
    oSheet.Rows.Cells(2, 1).Font.Bold = True
    oSheet.Rows.Cells(3, 1).Formula = "From Date : " + Format(FromDate.Value, "DD/MM/YYYY") + " To Date : " + Format(ToDate.Value, "DD/MM/YYYY")
    oSheet.Rows.Cells(3, 1).Font.Size = 11
    oSheet.Rows.Cells(3, 1).Font.Bold = True

    oSheet.Rows.Cells(4, 1).Formula = "Script wise Profit"

    oSheet.Rows.Cells(4, 1).Font.Size = 11

    oSheet.Rows.Cells(4, 1).Font.Bold = True
'    oSheet.Rows.Cells(5, 1).Formula = CmbCode.Text
    oSheet.Rows.Cells(5, 1).Font.Size = 11
    oSheet.Rows.Cells(5, 1).Font.Bold = True

    y = 6

    oSheet.Rows.Cells(y + 1, 1) = "Code"
    oSheet.Rows.Cells(y + 1, 2) = "Name"
    oSheet.Rows.Cells(y + 1, 3) = "Qty"
    oSheet.Rows.Cells(y + 1, 4) = "Fifo Rate"
    oSheet.Rows.Cells(y + 1, 5) = "Fifo Value"
    oSheet.Rows.Cells(y + 1, 6) = "Profit/Loss"
    oSheet.Cells(y + 1, 1).Borders.LineStyle = xlContinuous
    oSheet.Cells(y + 1, 2).Borders.LineStyle = xlContinuous
    oSheet.Cells(y + 1, 3).Borders.LineStyle = xlContinuous
    oSheet.Cells(y + 1, 4).Borders.LineStyle = xlContinuous
    oSheet.Cells(y + 1, 5).Borders.LineStyle = xlContinuous
    oSheet.Cells(y + 1, 6).Borders.LineStyle = xlContinuous
    
    y = y + 2
    mstr = "Select * from tmpProfit  Order By Code"
    mRecordset.Open mstr, mConn, adOpenDynamic, adLockReadOnly
    If mRecordset.EOF <> True Then
        Do While mRecordset.EOF <> True
            oSheet.Cells(y, 1) = mRecordset.Fields(0)
            oSheet.Cells(y, 2) = mRecordset.Fields(1)
            oSheet.Cells(y, 3) = mRecordset.Fields(2)
            oSheet.Cells(y, 4) = mRecordset.Fields(3)
            oSheet.Cells(y, 5) = mRecordset.Fields(4)
            oSheet.Cells(y, 6) = mRecordset.Fields(5)
            oSheet.Cells(y + 1, 1).Borders.LineStyle = xlContinuous
            oSheet.Cells(y + 1, 2).Borders.LineStyle = xlContinuous
            oSheet.Cells(y + 1, 3).Borders.LineStyle = xlContinuous
            oSheet.Cells(y + 1, 4).Borders.LineStyle = xlContinuous
            oSheet.Cells(y + 1, 5).Borders.LineStyle = xlContinuous
            oSheet.Cells(y + 1, 6).Borders.LineStyle = xlContinuous
            oSheet.Cells(y + 1, 1).Borders.LineStyle = xlContinuous
            oSheet.Cells(y, 2).Borders.LineStyle = xlContinuous
            oSheet.Cells(y, 3).Borders.LineStyle = xlContinuous
            oSheet.Cells(y, 4).Borders.LineStyle = xlContinuous
            oSheet.Cells(y, 5).Borders.LineStyle = xlContinuous
            oSheet.Cells(y, 6).Borders.LineStyle = xlContinuous
            y = y + 1
            mRecordset.MoveNext
        Loop
    End If
    mRecordset.Close
    
    oSheet.Rows.Cells(y, 1) = "TOTAL"
    oSheet.Rows.Cells(y, 1).Font.Bold = True
    oSheet.Rows.Cells(y, 3) = "=Sum(C8:C" & y - 1 & ")"
    oSheet.Rows.Cells(y, 3).Font.Bold = True
    oSheet.Rows.Cells(y, 5) = "=Sum(E8:E" & y - 1 & ")"
    oSheet.Rows.Cells(y, 5).Font.Bold = True
    oSheet.Rows.Cells(y, 6) = "=Sum(F8:F" & y - 1 & ")"
    oSheet.Rows.Cells(y, 6).Font.Bold = True
    
    oSheet.Columns.AutoFit
    oSheet.Protect "Abc"
    oExcel.Visible = True
Unload Me
End Sub

Private Sub CmdSelectAll_Click()

If LstProdGroup.ListCount <> Lcount Then
    Lcount = 0
    Do While LstProdGroup.ListCount <> Lcount
          LstProdGroup.Selected(Lcount) = True
          Lcount = Lcount + 1
    Loop
    CmdSelectAll.Caption = "UnSelect All"
ElseIf LstProdGroup.ListCount = Lcount Then
    Lcount = Lcount - 1
    Do While Lcount <> -1
          If Lcount <> -1 Then
            LstProdGroup.Selected(Lcount) = False
            Lcount = Lcount - 1
          End If
    Loop
    CmdSelectAll.Caption = "Select All"
End If
End Sub

Private Sub cmdgroupselect_Click()
    gridselectunselect gridgroup, cmdgroupselect, 0, ImageSelect
    If cmdgroupselect.Caption = "&Select All" Then
        cmdgroupselect.Caption = "&Unselect All"
    Else
        cmdgroupselect.Caption = "&Select All"
    End If
End Sub

Private Sub Form_Load()
    'Call Main
'    TxtServer.Text = "(local)"
'    TxtDataBase.Text = "TfatDemo"
    ToDate.Value = Now
    FromDate.Value = Now
    Dim mCnn As New ADODB.Connection, nRS As New ADODB.Recordset

    mCnn.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;pwd=Parmeshwar"
    nRS.Open "Select * from SQLServer", mCnn, adOpenKeyset, adLockPessimistic
    If nRS.EOF <> True Then
        TxtServer.Text = nRS!ServerName
        TxtDataBase.Text = nRS!DatabaseName
    End If
    nRS.Close
    mCnn.Close
    Set mConn = Nothing
    mConn.Open "Provider=SQLOLEDB.1;uid=SA;Initial Catalog=" & TxtDataBase.Text & ";Data Source=" & TxtServer.Text & ";pwd=suc357"
    mConn.CursorLocation = adUseClient
'    mRs.Open "Select Code+'-'+Name as Name from itemmaster where flag='G' Order By Code", mConn, adOpenStatic, adLockReadOnly
'    CmbCode.Clear
'    While mRs.EOF <> True
'        CmbCode.AddItem IIf(IsNull(mRs!Name), "  ", mRs!Name)
'        mRs.MoveNext
'    Wend
'    mRs.Close
    Dim rsgroup As New ADODB.Recordset
    rsgroup.CursorLocation = adUseClient
    rsgroup.Open "select name+'-'+Code as Name from itemmaster where flag='G' order by 1", mConn, adOpenStatic, adLockReadOnly, adCmdText
    If rsgroup.RecordCount > 0 Then
        gridgroup.Clear
        'Do Until rsgroup.EOF
         Set gridgroup.DataSource = rsgroup
        ' rsgroup!Name
        '    rsgroup.MoveNext
        'Loop
    End If
    rsgroup.Close
    gridgroup.ColWidth(0) = 300
    gridgroup.ColWidth(1) = 2500
    
End Sub


Public Function FindValue(ByVal xsqlstr As String)
    FindValue = ""
    mRs1.CursorLocation = adUseClient
    mRs1.Open xsqlstr, mConn, adOpenStatic, adLockReadOnly, adCmdText
    If mRs1.RecordCount > 0 Then FindValue = mRs1.Fields(0)
    mRs1.Close
End Function
Private Function groupcollect()
    xGrpCode = ""
    For i = 1 To gridgroup.Rows - 1
        gridgroup.Col = 0
        gridgroup.Row = i
        If gridgroup.CellPicture.Type <> 0 Then
            xGrpCode = xGrpCode + "'" + Right(gridgroup.TextMatrix(i, 1), 6) + "',"
        End If
    Next
    If xGrpCode <> "" Then xGrpCode = Mid(xGrpCode, 1, Len(xGrpCode) - 1)
End Function

Private Sub gridgroup_DblClick()
    gridgroup.Row = gridgroup.RowSel
    gridgroup.Col = 0
    If gridgroup.CellPicture.Type = 0 Then
        Set gridgroup.CellPicture = ImageSelect.Picture
    Else
        Set gridgroup.CellPicture = LoadPicture()
    End If
End Sub
Public Function gridselectunselect(xgrid As MSHFlexGrid, xcmdbutton As XPButton, xcol As Integer, xpicture As Image)
    Dim i As Integer
    For i = xgrid.FixedRows To xgrid.Rows - 1
        xgrid.Col = xcol
        xgrid.Row = i
        If xcmdbutton.Caption = "&Select All" Then
            Set xgrid.CellPicture = xpicture.Picture
        Else
            Set xgrid.CellPicture = LoadPicture()
        End If
    Next
End Function
