VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{E644C91B-78F7-4D86-8316-181A41A236A9}#1.0#0"; "XPButton.ocx"
Begin VB.Form FrmScriptPnL 
   ClientHeight    =   4620
   ClientLeft      =   120
   ClientTop       =   420
   ClientWidth     =   7575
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
   ScaleHeight     =   4620
   ScaleWidth      =   7575
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox CmbCode 
      Height          =   315
      Left            =   1560
      TabIndex        =   9
      Text            =   "Combo1"
      Top             =   3000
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
      Format          =   103153665
      CurrentDate     =   42427
   End
   Begin ProjetXPButton.XPButton CmdGenerate 
      Height          =   375
      Left            =   5880
      TabIndex        =   4
      Top             =   3840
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
      Format          =   103153665
      CurrentDate     =   42427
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
      Picture         =   "FrmScriptPnL.frx":AAB5
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image1 
      Height          =   645
      Left            =   240
      Picture         =   "FrmScriptPnL.frx":F06E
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

Private Sub CmdGenerate_Click()
Dim xGrpCode As String, SqlString
Dim mCount As Integer, mRows As Integer, mCols As Integer
If CmbCode.Text = "" Then
    MsgBox "Script Not selected", vbOKOnly + vbInformation
    Exit Sub
End If

'Set oExcel = CreateObject("Excel.Application")
'
'oExcel.Visible = True
'   Set oBook = oExcel.Workbooks.Add
'
'
'   'Add data to cells of the first worksheet in the new workbook
'   Set oSheet = oBook.Worksheets(1)
   mCount = 0
  ' Do While mCount <> LstProdGroup.ListCount
  '     If LstProdGroup.Selected(mCount) = True Then
  '          xGrpCode = "'" + Mid(LstProdGroup.List(mCount), 1, 6) + "'," + xGrpCode
  '     End If
  '     mCount = mCount + 1
  ' Loop
'If xGrpCode <> "" Then xGrpCode = Mid(xGrpCode, 1, Len(xGrpCode) - 1)

'    ToggleCutCopyAndPaste (False)

xGrpCode = "'" + Mid(CmbCode.Text, 1, InStr(1, CmbCode.Text, "-") - 1) + "'"

If FindValue("SELECT name FROM SYSOBJECTS WHERE name='xTempData'") <> "" Then mConn.Execute "DROP TABLE xTempData"
If FindValue("SELECT name FROM SYSOBJECTS WHERE name='xTempData'") = "" Then
    mConn.Execute "Create Table xtempData (Code varchar(100),Qty MOney,Amt Money,NetProfit Money)"
End If
        If FindValue("SELECT name FROM SYSOBJECTS WHERE name='xTempStock'") <> "" Then mConn.Execute "DROP TABLE xTempStock"
        
mConn.Execute "SELECT * INTO xTempStock from Stock WHERE code in (select Code From Itemmaster Where GRP  in (" & xGrpCode & ") And flag ='l') "


Dim mRec As New ADODB.Recordset

mRec.Open "Select * from Itemmaster Where Code in (Select code from itemmaster i where  GRP  in (" & xGrpCode & ") And flag ='l')  Order By Code", mConn, adOpenDynamic, adLockReadOnly

If mRec.EOF <> True Then
    Do While mRec.EOF <> True
        If FindValue("SELECT name FROM SYSOBJECTS WHERE name='Abc'") <> "" Then mConn.Execute "DROP TABLE Abc"
        SqlString = " select Top 1 dateadd(d,-1,'" + Format(FromDate.Value, "DD-MMM-YYYY") + "') as Docdate, (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)*"
        SqlString = SqlString + " (select top 1 rate  From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0 And Qty>0 Order by DocDate desc)  AS OpeningAmt, "
        SqlString = SqlString + " (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0) AS OpeningQty, "
        SqlString = SqlString + " 0  AS PurchaseAmt,  0  AS PurchaseQty, 0 AS SalesAmt, 0  AS SalesQty,0  as [Gross Profit Amt], (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)"
        SqlString = SqlString + "   AS ClosingQty, (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)*"
        SqlString = SqlString + "(select top 1 rate  From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0 And Qty>0 Order by DocDate desc)  AS ClosingAmt  from xTempStock"
        SqlString = SqlString + " INNER JOIN ItemMaster ON ItemMaster.Code = xTempStock.Code INNER JOIN  ItemDetail itemrates ON itemrates.code = xTempStock.code  where  "
        SqlString = SqlString + " xTempStock.code in ('" & mRec!Code & "')"
        
        SqlString = SqlString + " Union All select xtempstock.Docdate,"
        SqlString = SqlString + " 0  AS OpeningAmt,"
        SqlString = SqlString + " 0 AS OpeningQty,"
        SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or xTempStock.subtype = 'RP' OR xTempStock.subtype = 'NP') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty>0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * rate, 2) ELSE 0 END)  AS PurchaseAmt,"
        SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or xTempStock.subtype = 'RP' OR xTempStock.subtype = 'NP') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty>0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty , 2) ELSE 0 END)  AS PurchaseQty,"
        SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or  xTempStock.subtype = 'RS' OR xTempStock.subtype = 'NS') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty<0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * - 1 * rate, 2) ELSE 0 END)  AS SalesAmt,"
        SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or  xTempStock.subtype = 'RS' OR xTempStock.subtype = 'NS') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty<0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * - 1 , 2) ELSE 0 END)  AS SalesQty,0  as [Gross Profit Amt],"
        SqlString = SqlString + " (CASE WHEN notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A'  THEN round(qty , 2) ELSE 0 END)  AS ClosingQty,"
        SqlString = SqlString + " (CASE WHEN notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A'  THEN round(qty * itemrates.fiforate, 2) ELSE 0 END)  AS ClosingAmt"
        SqlString = SqlString + "  from xTempStock INNER JOIN ItemMaster ON ItemMaster.Code = xTempStock.Code INNER JOIN  ItemDetail itemrates ON itemrates.code = xTempStock.code  where xTempStock.code in ('" & mRec!Code & "') And Docdate between  '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and '" + Format(ToDate.Value, "DD-MMM-YYYY") + "'  order by 1"
        
        
        
        mRs.Open SqlString, mConn, adOpenStatic, adLockReadOnly
        
        If FindValue("SELECT name FROM SYSOBJECTS WHERE name='xTempGroup'") <> "" Then mConn.Execute "DROP TABLE xTempGroup"
        
        SqlString = "Select * into xTempGroup From ( Select Top 1 dateadd(d,-1,'" + Format(FromDate.Value, "DD-MMM-YYYY") + "') as Docdate,  (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)*"
        SqlString = SqlString + " (select top 1 rate  From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0 And Qty>0 Order by DocDate desc)  AS OpeningAmt, "
        SqlString = SqlString + " (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0) AS OpeningQty, "
        SqlString = SqlString + " 0  AS PurchaseAmt,  0  AS PurchaseQty, 0 AS SalesAmt, 0  AS SalesQty,0  as [Gross Profit Amt], (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)"
        SqlString = SqlString + "   AS ClosingQty, (select isnull(Sum(Qty),0) From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0)*"
        SqlString = SqlString + "(select top 1 rate  From Stock S Where code = xtempstock.code and docdate <'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and notinstock = 0 And Qty>0 Order by DocDate desc)  AS ClosingAmt  from xTempStock"
        SqlString = SqlString + " INNER JOIN ItemMaster ON ItemMaster.Code = xTempStock.Code INNER JOIN  ItemDetail itemrates ON itemrates.code = xTempStock.code  where "
        SqlString = SqlString + " xTempStock.code in ('" & mRec!Code & "') "
        
        SqlString = SqlString + "  Union All  select xtempstock.Docdate,"
        SqlString = SqlString + " 0  AS OpeningAmt,"
        SqlString = SqlString + " 0 AS OpeningQty,"
        SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or xTempStock.subtype = 'RP' OR xTempStock.subtype = 'NP') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty>0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * rate, 2) ELSE 0 END)  AS PurchaseAmt,"
        SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or xTempStock.subtype = 'RP' OR xTempStock.subtype = 'NP') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty>0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty , 2) ELSE 0 END)  AS PurchaseQty,"
        SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or  xTempStock.subtype = 'RS' OR xTempStock.subtype = 'NS') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty<0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * - 1 * rate, 2) ELSE 0 END)  AS SalesAmt,"
        SqlString = SqlString + " (CASE WHEN (xTempStock.subtype = 'IA' or  xTempStock.subtype = 'RS' OR xTempStock.subtype = 'NS') AND notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' And Qty<0 And Docdate Between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' THEN round(qty * - 1 , 2) ELSE 0 END)  AS SalesQty,0 as [Gross Profit Amt],"
        SqlString = SqlString + " (CASE WHEN notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' THEN round(abs(qty) , 2) ELSE 0 END)  AS ClosingQty,"
        SqlString = SqlString + " (CASE WHEN notinstock = 0 AND LEFT(xTempStock.authorise, 1) = 'A' THEN round(abs(qty) * itemrates.fiforate, 2) ELSE 0 END)  AS ClosingAmt"
        SqlString = SqlString + "  from xTempStock INNER JOIN ItemMaster ON ItemMaster.Code = xTempStock.Code INNER JOIN  ItemDetail itemrates ON itemrates.code = xTempStock.code  where xTempStock.code in ('" & mRec!Code & "') And Docdate between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And  '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' ) as a    "
        
        
        
        mConn.Execute SqlString
        
        
        'mRs1.Open " select distinct productgroup from xTempGroup", mConn, adOpenStatic, adLockReadOnly
        mRows = 3
        y = 3
        
        
        'While mRs1.EOF <> True
            
            'oSheet.Rows.Cells(Y + 3, 13) = "Closing Amt"
            
            'oSheet.Rows.Cells(y + 3, 14) = " "
            'oSheet.Rows(y + 3).Font.Bold = True
            Dim mPQty As Double, mNetamt As Double
                                            mPQty = 0
                                            mNetamt = 0
                                        
           ' mRs.MoveFirst
            y = y + 4
            Dim i As Integer
            i = 1
            While mRs.EOF <> True
                   'For X = 0 To mRs.RecordCount
                        If mRs.EOF <> True Then
                            'If mRs1.Fields(0).Value = mRs!productgroup Then
                               ' For mCols = 0 To 12
                                '    If mCols = 9 Then
                                            
                                        If Val(mRs.Fields("SalesQty")) <> 0 Then
                                            Dim mStr As String
                                           If FindValue("Select isnull(Column_Name,'') From INFORMATION_SCHEMA.COLUMNS Where Table_Name ='xTempGroup' And Column_Name = 'Pending'") = "" Then
                                                mConn.Execute "Alter Table xTempGroup Add Pending Money"
                                                mConn.Execute "Update xTempGroup Set Pending = Case When PurchaseQty + abs(SalesQty) = 0 then OpeningQty Else PurchaseQty ENd"
                                           End If
                                            
                                            mStr = "Select * From xTempGroup Where (cast(PurchaseQty as Money) <>0 or cast(OpeningQty as Money)<>0) and Docdate <='" & Format(mRs.Fields(0), "DD-MMM-YYYY") & "' and Pending<>0 Order By Docdate"
                                            Dim Abc As New ADODB.Recordset
                                            Abc.Open mStr, mConn, adOpenDynamic, adLockReadOnly
                                            If Abc.RecordCount <> 0 Then
                                            Abc.MoveFirst
                                                Do While Abc.EOF <> True
                                                    
                                                    If Val(mRs.Fields("SalesQty")) >= Val(Abc.Fields("Pending")) Then
                                                        mPQty = Val(Abc.Fields("Pending"))
                                                            If Val(Abc.Fields("Pending")) <> Val(Abc.Fields("PurchaseQty")) And Val(Abc.Fields("PurchaseAmt")) <> 0 Then
                                                                Dim mRit As String
                                                                mRit = Val(Abc.Fields("PurchaseAmt")) / Val(Abc.Fields("PurchaseQty"))
                                                                mNetamt = mNetamt + Round(Val(Abc.Fields("Pending")) * Val(mRit), 2)
                                                                mNetamt = mNetamt + IIf(Val(Abc.Fields("PurchaseAmt")) = 0, Val(Abc.Fields("OpeningAmt")), 0)
                                                            ElseIf Val(Abc.Fields("PurchaseAmt")) = 0 Then
                                                                mRit = Val(Abc.Fields("OpeningAmt")) / Val(Abc.Fields("OpeningQty"))
                                                                mNetamt = Round(Val(Abc.Fields("Pending")) * Val(mRit), 2)
                                                            End If
                                                            mConn.Execute "Update xTempGroup Set Pending = 0 Where Docdate ='" + Format(Abc.Fields(0), "DD-MMM-YYYY") + "' And PurchaseAmt = " & Abc!PurchaseAmt & ""
                                                            If FindValue("Select isnull(Column_Name,'') From INFORMATION_SCHEMA.COLUMNS Where Table_Name ='xTempGroup' And Column_Name = 'NetProfit'") = "" Then
                                                                 mConn.Execute "Alter Table xTempGroup Add NetProfit Money"
                                                                 mConn.Execute "Update xTempGroup Set NetProfit = isnull(NetProfit,0)+" & IIf(Val(mRs!SalesAmt) = 0, 0, Val(mRs!SalesAmt) - Val(mNetamt)) & " Where Docdate ='" + Format(Abc.Fields(0), "DD-MMM-YYYY") + "'  And PurchaseAmt = " & Abc!PurchaseAmt & ""
                                                            Else
                                                                 mConn.Execute "Update xTempGroup Set NetProfit = isnull(NetProfit,0)+" & IIf(Val(mRs!SalesAmt) = 0, 0, Val(mRs!SalesAmt) - Val(mNetamt)) & " Where Docdate ='" + Format(Abc.Fields(0), "DD-MMM-YYYY") + "'  And PurchaseAmt = " & Abc!PurchaseAmt & ""
                                                            End If
                                            
                                                                If Val(mRs.Fields("SalesQty")) <= Val(Abc.Fields("Pending")) Then
                                                                    Abc.MoveLast
                                                                End If
                                                            
                                                    ElseIf Val(mRs.Fields("SalesQty")) < Val(Abc.Fields("Pending")) Then
                                                      '  mPQty = mPQty + Val(Abc.Fields("Pending"))
                                                        mPQty = Val(Abc.Fields("Pending")) - Val(mRs.Fields("SalesQty"))
                                                        Dim mP As Double
                                                        mP = Val(Abc.Fields("Pending")) - Val(mPQty)
                                                        Dim a As String
                                                            If Val(Abc.Fields("PurchaseAmt")) <> 0 Then
                                                               mRit = Val(Abc.Fields("PurchaseAmt")) / Val(Abc.Fields("PurchaseQty"))
                                                               mNetamt = Round(Val(mRs.Fields("SalesQty")) * Val(mRit), 2)
                                                            Else
                                                                mNetamt = IIf(Val(Abc.Fields("PurchaseAmt")) = 0, Abs(Val(mRs.Fields("SalesQty"))) * Val(Abc.Fields("OpeningAmt")) / Val(Abc.Fields("OpeningQty")), 0)
                                                            End If
                                                            mConn.Execute "Update xTempGroup Set Pending  = " & mPQty & " Where Docdate ='" + Format(Abc.Fields(0), "DD-MMM-YYYY") + "'  And PurchaseAmt = " & Abc!PurchaseAmt & ""
                                                            If FindValue("Select isnull(Column_Name,'') From INFORMATION_SCHEMA.COLUMNS Where Table_Name ='xTempGroup' And Column_Name = 'NetProfit'") = "" Then
                                                                 mConn.Execute "Alter Table xTempGroup Add NetProfit Money"
                                                                 mConn.Execute "Update xTempGroup Set NetProfit = isnull(NetProfit,0)+" & IIf(Val(mRs!SalesAmt) = 0, 0, Val(mRs!SalesAmt) - Val(mNetamt)) & " Where Docdate ='" + Format(Abc.Fields(0), "DD-MMM-YYYY") + "'  And PurchaseAmt = " & Abc!PurchaseAmt & ""
                                                            Else
                                                                 mConn.Execute "Update xTempGroup Set NetProfit = isnull(NetProfit,0)+" & IIf(Val(mRs!SalesAmt) = 0, 0, Val(mRs!SalesAmt) - Val(mNetamt)) & " Where Docdate ='" + Format(Abc.Fields(0), "DD-MMM-YYYY") + "'  And PurchaseAmt = " & Abc!PurchaseAmt & ""
                                                            End If
                                        
                                                            Abc.MoveLast
                                                    End If
                                                    i = i + 1
                                                    Abc.MoveNext
                                                Loop
                                            End If
                                            Abc.Close
                                        End If
                                    End If
                               mRs.MoveNext
                            'End If
                        'End If
                   
                   'Next
                
            Wend
        mRs.Close
    
    Dim mRecordset As New ADODB.Recordset, mClAmt As Double
    If FindValue("Select isnull(Column_Name,'') From INFORMATION_SCHEMA.COLUMNS Where Table_Name ='xTempGroup' And Column_Name = 'Pending'") = "" Then
        mConn.Execute "Alter Table xTempGroup Add Pending Money"
        mConn.Execute "Update xTempGroup Set Pending = Case When PurchaseQty + abs(SalesQty) = 0 then OpeningQty Else PurchaseQty ENd"
    End If
    
    mStr = "Select   isnull(Sum(Pending*(case when PurchaseAmt= 0.00 then 1 else PurchaseAmt End)/(case when PurchaseQty= 0.00 then 1 else PurchaseQty End)),0) as A from xtempgroup Where pending <> 0"
    mRecordset.Open mStr, mConn, adOpenDynamic, adLockReadOnly
    If mRecordset.EOF <> True Then
        mClAmt = Val(IIf(IsNull(mRecordset.Fields(0)) = True, 0, mRecordset.Fields(0)))
    End If
    mRecordset.Close
    
    Dim mQtyT As Double, mNetProfit As Double
    mStr = "Select   Sum(isnull(pending,0)) as Qty from xtempgroup Where pending <> 0"
    mRecordset.Open mStr, mConn, adOpenDynamic, adLockReadOnly
    If mRecordset.EOF <> True Then
        mQtyT = Val(IIf(IsNull(mRecordset.Fields(0)) = True, 0, mRecordset.Fields(0)))
    End If
    mRecordset.Close
    
    If FindValue("Select isnull(Column_Name,'') From INFORMATION_SCHEMA.COLUMNS Where Table_Name ='xTempGroup' And Column_Name = 'NetProfit'") = "" Then
         mConn.Execute "Alter Table xTempGroup Add NetProfit Money"
    End If
    mStr = "Select   Sum(isnull(NetProfit,0)) as Qty from xtempgroup "
    mRecordset.Open mStr, mConn, adOpenDynamic, adLockReadOnly
    If mRecordset.EOF <> True Then
        mNetProfit = Val(IIf(IsNull(mRecordset.Fields(0)) = True, 0, mRecordset.Fields(0)))
    End If
    mRecordset.Close
    
    
    mConn.Execute "Insert into xtempData (Code,Qty,AMt,Netprofit) Values ('" + mRec!Code + "'," & mQtyT & "," & mClAmt & "," & mNetProfit & ") "
 
    mRec.MoveNext
    Loop
End If
mRec.Close
Set oExcel = CreateObject("Excel.Application")


   Set oBook = oExcel.Workbooks.Add


   'Add data to cells of the first worksheet in the new workbook
   Set oSheet = oBook.Worksheets(1)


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
            y = y + 1

            oSheet.Rows.Cells(3, 1).Formula = "From Date : " + Format(FromDate.Value, "DD/MM/YYYY") + " To Date : " + Format(ToDate.Value, "DD/MM/YYYY")
            oSheet.Rows.Cells(3, 1).Font.Size = 11
            oSheet.Rows.Cells(3, 1).Font.Bold = True

            oSheet.Rows.Cells(4, 1).Formula = "Script wise Profit"

            oSheet.Rows.Cells(4, 1).Font.Size = 11

            oSheet.Rows.Cells(4, 1).Font.Bold = True

            oSheet.Rows.Cells(5, 1).Formula = CmbCode.Text

            oSheet.Rows.Cells(5, 1).Font.Size = 11
            oSheet.Rows.Cells(5, 1).Font.Bold = True
y = 6
            oSheet.Rows.Cells(y, 1) = "Code"
            oSheet.Rows.Cells(y, 2) = "Name"
            oSheet.Rows.Cells(y, 3) = "Qty "
            oSheet.Rows.Cells(y, 4) = "Value"
            oSheet.Rows.Cells(y, 5) = "Net Profit"
            
            oSheet.Cells(y, 1).Borders.LineStyle = xlContinuous
            oSheet.Cells(y, 2).Borders.LineStyle = xlContinuous
            oSheet.Cells(y, 3).Borders.LineStyle = xlContinuous
            oSheet.Cells(y, 4).Borders.LineStyle = xlContinuous
            oSheet.Cells(y, 5).Borders.LineStyle = xlContinuous
            oSheet.Cells(y, 1).Font.Bold = True
            oSheet.Cells(y, 3).Font.Bold = True
            oSheet.Cells(y, 4).Font.Bold = True
            oSheet.Cells(y, 5).Font.Bold = True
              oSheet.Cells(y, 5).Font.Bold = True
    
          '  oSheet.Cells(y, 6).Borders.LineStyle = xlContinuous
y = 7
    mRec.Open "Select (Select name from itemmaster where Code = xtempdata.code) as Iname,Qty*isnull((select Top 1 Fiforate From Itemdetail Where Code = xtempdata.Code),0) as value, * From xTempData Where NetProfit>0 And Qty<> 0 Order By code ", mConn, adOpenDynamic, adLockReadOnly
    If mRec.EOF <> True Then
        Do While mRec.EOF <> True
            oSheet.Cells(y, 1) = mRec!Code
            oSheet.Cells(y, 2) = mRec!IName
            oSheet.Cells(y, 3) = mRec!Qty
            oSheet.Cells(y, 4) = mRec!Value
            oSheet.Cells(y, 5) = mRec!NetProfit
            oSheet.Cells(y, 1).Borders.LineStyle = xlContinuous
            oSheet.Cells(y, 2).Borders.LineStyle = xlContinuous
            oSheet.Cells(y, 3).Borders.LineStyle = xlContinuous
            oSheet.Cells(y, 4).Borders.LineStyle = xlContinuous
            oSheet.Cells(y, 5).Borders.LineStyle = xlContinuous
            y = y + 1
            mRec.MoveNext
        Loop
    End If
    mRec.Close
    
    oSheet.Cells(y, 1).Font.Bold = True
    oSheet.Cells(y, 3).Font.Bold = True
    oSheet.Cells(y, 4).Font.Bold = True
    oSheet.Cells(y, 5).Font.Bold = True
    
    oSheet.Cells(y, 1) = "TOTAL"
    oSheet.Cells(y, 1).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 2).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 3).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 4).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 5).Borders.LineStyle = xlContinuous
    oSheet.Cells(y, 3) = "=Sum(C7:C" & y - 1 & ")"
    oSheet.Cells(y, 4) = "=Sum(D7:D" & y - 1 & ")"
    oSheet.Cells(y, 5) = "=Sum(E7:E" & y - 1 & ")"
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

Private Sub Form_Load()
    'Call Main
    TxtServer.Text = "(local)"
    TxtDataBase.Text = "TfatDemo"
    ToDate.Value = Now
    FromDate.Value = Now
    Set mConn = Nothing
    mConn.Open "Provider=SQLOLEDB.1;uid=SA;Initial Catalog=" & TxtDataBase.Text & ";Data Source=" & TxtServer.Text & " "
    mConn.CursorLocation = adUseClient
    mRs.Open "Select Code+'-'+Name as Name from itemmaster where flag='G' Order By Code", mConn, adOpenStatic, adLockReadOnly
    CmbCode.Clear
    While mRs.EOF <> True
        CmbCode.AddItem IIf(IsNull(mRs!Name), "  ", mRs!Name)
        mRs.MoveNext
    Wend
    mRs.Close
End Sub


Public Function FindValue(ByVal xsqlstr As String)
    FindValue = ""
    mRs1.CursorLocation = adUseClient
    mRs1.Open xsqlstr, mConn, adOpenStatic, adLockReadOnly, adCmdText
    If mRs1.RecordCount > 0 Then FindValue = mRs1.Fields(0)
    mRs1.Close
End Function
