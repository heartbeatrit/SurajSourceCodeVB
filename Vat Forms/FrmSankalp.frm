VERSION 5.00
Object = "{E644C91B-78F7-4D86-8316-181A41A236A9}#1.0#0"; "XPButton.ocx"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmSankalp 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Sankalp Online Report"
   ClientHeight    =   2265
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   5355
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2265
   ScaleWidth      =   5355
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox CmbComp 
      Height          =   315
      Left            =   1080
      TabIndex        =   7
      Text            =   "Combo1"
      Top             =   240
      Width           =   4095
   End
   Begin MSComCtl2.DTPicker DTPStart 
      Height          =   330
      Left            =   1320
      TabIndex        =   0
      Top             =   840
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   582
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
      Format          =   84344833
      CurrentDate     =   40355
   End
   Begin ProjetXPButton.XPButton CmdGenerate 
      DragIcon        =   "FrmSankalp.frx":0000
      Height          =   375
      Left            =   3600
      TabIndex        =   1
      Top             =   1560
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      Caption         =   "&Generate"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComCtl2.DTPicker DTPEnd 
      Height          =   330
      Left            =   3840
      TabIndex        =   2
      Top             =   840
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   582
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
      Format          =   84344833
      CurrentDate     =   40355
   End
   Begin MSForms.Label Lblfromdate 
      Height          =   255
      Left            =   240
      TabIndex        =   6
      Top             =   840
      Width           =   975
      BackColor       =   16777215
      VariousPropertyBits=   8388627
      Caption         =   "From Date"
      Size            =   "1720;450"
      FontName        =   "Tahoma"
      FontEffects     =   1073741825
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.Label LblToDate 
      Height          =   255
      Left            =   2880
      TabIndex        =   5
      Top             =   840
      Width           =   855
      BackColor       =   16777215
      VariousPropertyBits=   8388627
      Caption         =   "To Date"
      Size            =   "1508;450"
      FontName        =   "Tahoma"
      FontEffects     =   1073741825
      FontHeight      =   195
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.Label Label1 
      Height          =   240
      Left            =   240
      TabIndex        =   4
      Top             =   240
      Width           =   690
      BackColor       =   16777215
      VariousPropertyBits=   276824083
      Caption         =   "Branch"
      Size            =   "1217;423"
      FontName        =   "Tahoma"
      FontEffects     =   1073741825
      FontHeight      =   195
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin VB.Label lblWait 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Please Wait..."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF8080&
      Height          =   285
      Left            =   1320
      TabIndex        =   3
      Top             =   1680
      Width           =   1620
   End
End
Attribute VB_Name = "FrmSankalp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mConnData As New ADODB.Connection, mConnTfat As New ADODB.Connection
Public mRs As New ADODB.Recordset
Public mRs1 As New ADODB.Recordset
Public mRs2 As New ADODB.Recordset
Public mRs3 As New ADODB.Recordset
Public mtax As New ADODB.Recordset
Public mBookType As New ADODB.Recordset
Public Database As String
Public nTfat As String, Server As String
Public mCount As Integer
Public SelBook As String
Public SelTax As String
Public Lcount As Integer
Public Lcount1 As Integer
Public Lcount2 As Integer
Public nBranch As String
Public gBranch As String, mconnstr As String
Dim FDate As String, TDate As String


Private Sub CmbComp_Change()
    CmdGenerate.Enabled = True
End Sub

Private Sub CmdGenerate_Click()
    FDate = Format(DTPStart.Value, "dd-mmm-yyyy")
    TDate = Format(DTPEnd.Value, "dd-mmm-yyyy")
    gBranch = Right(CmbComp.Text, 6)
    Dim OExcel As Excel.Application
            Dim oBook As Workbook
            Dim oSheet As Worksheet
            Dim sqlstring As String
            Set OExcel = CreateObject("Excel.Application")
            'OExcel.Visible = True
            Set oBook = OExcel.Workbooks.Add
            'Add data to cells of the first worksheet in the new workbook
            Set oSheet = oBook.Worksheets(1)
            oSheet.Activate
            'oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
            
            ' for Report Heading
            oSheet.Rows.Cells(1, 1).Formula = "Article"
            oSheet.Rows.Cells(1, 2).Formula = "Art"
            oSheet.Rows.Cells(1, 3).Formula = ""
            oSheet.Rows.Cells(1, 4).Formula = ""
            oSheet.Rows.Cells(1, 5).Formula = ""
            oSheet.Rows.Cells(1, 6).Formula = ""
            oSheet.Rows.Cells(1, 7).Formula = ""
            oSheet.Rows.Cells(1, 8).Formula = ""
            oSheet.Rows.Cells(1, 9).Formula = ""
            oSheet.Rows.Cells(1, 10).Formula = ""
            oSheet.Rows.Cells(1, 11).Formula = ""
            oSheet.Rows.Cells(1, 12).Formula = ""
            oSheet.Rows.Cells(1, 13).Formula = ""
            oSheet.Rows.Cells(1, 14).Formula = ""
            oSheet.Rows.Cells(1, 15).Formula = ""
            oSheet.Rows.Cells(1, 16).Formula = ""
            oSheet.Rows.Cells(1, 17).Formula = ""
            oSheet.Rows.Cells(1, 18).Formula = ""
            oSheet.Rows.Cells(1, 19).Formula = ""
            oSheet.Rows.Cells(1, 20).Formula = ""
            oSheet.Rows.Cells(1, 21).Formula = ""
            oSheet.Rows.Cells(1, 22).Formula = ""
            oSheet.Rows.Cells(1, 23).Formula = ""
            oSheet.Rows.Cells(1, 24).Formula = ""
            oSheet.Rows.Cells(1, 25).Formula = ""
            oSheet.Rows.Cells(1, 26).Formula = ""
            oSheet.Rows.Cells(1, 27).Formula = ""
            oSheet.Rows.Cells(1, 28).Formula = ""
            oSheet.Rows.Cells(1, 29).Formula = ""
            oSheet.Rows.Cells(1, 30).Formula = ""
            oSheet.Rows.Cells(1, 31).Formula = ""
            oSheet.Rows.Cells(1, 32).Formula = ""
            oSheet.Rows.Cells(1, 33).Formula = ""
            oSheet.Rows.Cells(1, 34).Formula = ""
            oSheet.Rows.Cells(1, 35).Formula = ""
            oSheet.Rows.Cells(1, 36).Formula = ""
            oSheet.Rows.Cells(1, 37).Formula = ""
            oSheet.Rows.Cells(1, 38).Formula = ""
            oSheet.Rows.Cells(1, 39).Formula = ""
            oSheet.Rows.Cells(1, 40).Formula = ""
            oSheet.Rows.Cells(1, 41).Formula = ""
           
            
            
            oSheet.Range("A1:AQ1").Font.Bold = True
'
'            'oSheet.Range("A13:AQ15").WrapText = True
'            oSheet.Range("A13:AQ15").HorizontalAlignment = xlCenter
'            oSheet.Range("A13:AQ15").VerticalAlignment = xlCenter
'            oSheet.Range("A13:AQ15").Borders(xlOutline).LineStyle = xlContinuous
'            oSheet.Range("A13:AQ15").Borders(xlBottom).LineStyle = xlContinuous
'            oSheet.Range("A13:AQ15").Borders(xlRight).LineStyle = xlContinuous
'            oSheet.Range("A13:AQ15").Borders(xlTop).LineStyle = xlContinuous
            
            Dim mTableCheck As New ADODB.Recordset
                mTableCheck.Open "Select Count(*) From Sysobjects Where Name = 'Tsa'", mConnData, adOpenDynamic, adLockReadOnly
            If mTableCheck.Fields(0) = 1 Then
                mConnData.Execute "Drop table Tsa"
            End If
            
            
            sqlstring = "Select month(r.docdate) as month,year(r.docdate) as year,ItemName=ItemMaster.Name,art=articlemaster.descr,Qty=Sum(R.Qty*-1) ,"
            sqlstring = sqlstring + " Amt=round(Sum((QTY*rate)*-1),2)   ,ARTICLE=(case when ARTICLEMASTER.CODE  in ('000006','000010','000021') then 'Beverages'"
            sqlstring = sqlstring + " when ARTICLEMASTER.code in ('000001','000002','000007','000012','000013','000014','000015','000016','000018','000019','000024') theN"
            sqlstring = sqlstring + " 'North Indian' else 'South Indian' end)  into tsa From rStock R"
            sqlstring = sqlstring + " Inner Join nature001.dbo.ItemMaster on ItemMaster.Code=R.Code"
            sqlstring = sqlstring + " inner join .nature001.dbo.articlemaster on articlemaster.code=itemmaster.article"
            sqlstring = sqlstring + " Where R.Branch='" + gBranch + "' and (R.DocDate Between '" + FDate + "' and '" + TDate + "')    And R.Canceled=0 AND bomitem=0"
            sqlstring = sqlstring + " Group by R.Code,ItemMaster.Name,articlemaster.descr,ARTICLEMASTER.CODE ,month(r.docdate),year(r.docdate)"
            
            mConnData.Execute sqlstring
            sqlstring = ""
            Dim mTableCheck1 As New ADODB.Recordset
                mTableCheck1.Open "Select Count(*) From Sysobjects Where Name = 't'", mConnData, adOpenDynamic, adLockReadOnly
            If mTableCheck1.Fields(0) = 1 Then
                mConnData.Execute "Drop table T"
            End If
            
            sqlstring = "select art ,article,sum(case when month=1 then qty else 1 end) as januaryqty,"
            sqlstring = sqlstring + " sum(case when month=1 then amt else 1 end) as januaryamt,"
            sqlstring = sqlstring + " sum(case when month=2 then qty else 1 end) as februaryqty,"
            sqlstring = sqlstring + " sum(case when month=2 then amt else 1 end) as februaryamt,"
            sqlstring = sqlstring + " sum(case when month=3 then qty else 1 end) as marchqty,"
            sqlstring = sqlstring + " sum(case when month=3 then amt else 1 end) as marchamt,"
            sqlstring = sqlstring + " sum(case when month=4 then qty else 1 end) as aprilqty,"
            sqlstring = sqlstring + " sum(case when month=4 then amt else 1 end) as aprilamt,"
            sqlstring = sqlstring + " sum(case when month=5 then qty else 1 end) as mayqty,"
            sqlstring = sqlstring + " sum(case when month=5 then amt else 1 end) as mayamt,"
            sqlstring = sqlstring + " sum(case when month=6 then qty else 1 end) as juneqty,"
            sqlstring = sqlstring + " sum(case when month=6 then amt else 1 end) as juneamt,"
            sqlstring = sqlstring + " sum(case when month=7 then qty else 1 end) as julyqty,"
            sqlstring = sqlstring + " sum(case when month=7 then amt else 1 end) as julyamt,"
            sqlstring = sqlstring + " sum(case when month=8 then qty else 1 end) as augustqty,"
            sqlstring = sqlstring + " sum(case when month=8 then amt else 1 end) as augustamt,"
            sqlstring = sqlstring + " sum(case when month=9 then qty else 1 end) as septemberqty,"
            sqlstring = sqlstring + " sum(case when month=9 then amt else 1 end) as septemberamt,"
            sqlstring = sqlstring + " sum(case when month=10 then qty else 1 end) as octoberqty,"
            sqlstring = sqlstring + " sum(case when month=10then amt else 1 end) as octoberamt,"
            sqlstring = sqlstring + " sum(case when month=11 then qty else 1 end) as novemberqty,"
            sqlstring = sqlstring + " sum(case when month=11 then amt else 1 end) as novemberamt,"
            sqlstring = sqlstring + " sum(case when month=12 then qty else 1 end) as decemberqty,"
            sqlstring = sqlstring + " sum(case when month=12 then amt else 1 end) as decemberamt"
            sqlstring = sqlstring + "  into t  from tsa"
            sqlstring = sqlstring + " group by art,article"
            sqlstring = sqlstring + " order by article,art"

            mConnData.Execute sqlstring
            
            
            sqlstring = "select article,art,sum(januaryqty) as januaryqty,sum(januaryamt) as januaryamt,"
            sqlstring = sqlstring + " (sum(januaryamt)/(select sum(januaryamt) from t)*100)  as januaryper,"
            sqlstring = sqlstring + " sum(februaryqty) as februaryqty,sum(februaryamt) as februaryamt,(sum(februaryamt)/(select sum(februaryamt) from t)*100)  as januaryper,"
            sqlstring = sqlstring + " sum(februaryqty) as februaryqty,sum(februaryamt) as februaryamt,(sum(februaryamt)/(select sum(februaryamt) from t)*100)  as februaryper,"
            sqlstring = sqlstring + " sum(marchqty) as marchqty,sum(marchamt) as marchamt,(sum(marchamt)/(select sum(marchamt) from t)*100)  as marchper,"
            sqlstring = sqlstring + " sum(aprilqty) as aprilqty,sum(aprilamt) as aprilamt,(sum(aprilamt)/(select sum(aprilamt) from t)*100)  as aprilper,"
            sqlstring = sqlstring + " sum(mayqty) as mayqty,sum(mayamt) as mayamt,(sum(mayamt)/(select sum(mayamt) from t)*100)  as mayper,"
            sqlstring = sqlstring + " sum(juneqty) as juneqty,sum(juneamt) as juneamt,(sum(juneamt)/(select sum(juneamt) from t)*100)  as juneper,"
            sqlstring = sqlstring + " sum(julyqty) as julyqty,sum(julyamt) as julyamt,(sum(julyamt)/(select sum(julyamt) from t)*100)  as julyper,"
            sqlstring = sqlstring + " sum(augustqty) as augustqty,sum(augustamt) as augustamt,(sum(augustamt)/(select sum(augustamt) from t)*100)  as augustper,"
            sqlstring = sqlstring + " sum(septemberqty) as septemberqty,sum(septemberamt) as septemberamt,(sum(septemberamt)/(select sum(septemberamt) from t)*100)  as septemberper,"
            sqlstring = sqlstring + " sum(octoberqty) as octoberqty,sum(octoberamt) as octoberamt,(sum(octoberamt)/(select sum(octoberamt) from t)*100)  as octoberper,"
            sqlstring = sqlstring + " sum(novemberqty) as novemberqty,sum(novemberamt) as novemberamt,(sum(novemberamt)/(select sum(novemberamt) from t)*100)  as novemberper,"
            sqlstring = sqlstring + " sum(decemberqty) as decemberqty,sum(decemberamt) as decemberamt,(sum(decemberamt)/(select sum(decemberamt) from t)*100)  as decemberper"
            sqlstring = sqlstring + " from t group by art,article"

            
            Set mRs = Nothing
            mRs.Open sqlstring, mConnData, adOpenStatic, adLockReadOnly
            
            Dim Row As Integer, Col As Integer, z As Integer, mRows As String
            Dim T1 As String, T7 As String, T13 As String, T19 As String, T25 As String, T31 As String, T37 As String
            Dim T2 As String, T8 As String, T14 As String, T20 As String, T26 As String, T32 As String, T38 As String
            Dim T3 As String, T9 As String, T15 As String, T21 As String, T27 As String, T33 As String, T39 As String
            Dim T4 As String, T10 As String, T16 As String, T22 As String, T28 As String, T34 As String, T40 As String
            Dim T5 As String, T11 As String, T17 As String, T23 As String, T29 As String, T35 As String, T41 As String
            Dim T6 As String, T12 As String, T18 As String, T24 As String, T30 As String, T36 As String, T42 As String
            z = 0
            Row = 2
            For Row = 2 To mRs.RecordCount - 1
                For Col = 0 To mRs.Fields.Count - 1
                    If Col = 0 Then
                        oSheet.Rows.Cells(Row, 1).Formula = mRs.Fields(0)
                    ElseIf Col = 1 Then
                        oSheet.Rows.Cells(Row, 2).Formula = mRs.Fields(1)
                    ElseIf Col = 2 Then
                        oSheet.Rows.Cells(Row, 3).Formula = mRs.Fields(2)
                        T1 = Val(T1) + Val(mRs.Fields(2))
                    ElseIf Col = 3 Then
                        oSheet.Rows.Cells(Row, 4).Formula = mRs.Fields(3)
                        T2 = Val(T2) + Val(mRs.Fields(3))
                    ElseIf Col = 4 Then
                        oSheet.Rows.Cells(Row, 5).Formula = mRs.Fields(4)
                        T3 = Val(T3) + Val(mRs.Fields(4))
                    ElseIf Col = 5 Then
                        oSheet.Rows.Cells(Row, 6).Formula = mRs.Fields(5)
                        T4 = Val(T4) + Val(mRs.Fields(5))
                    ElseIf Col = 6 Then
                        oSheet.Rows.Cells(Row, 7).Formula = mRs.Fields(6)
                        T5 = Val(T5) + Val(mRs.Fields(6))
                    ElseIf Col = 7 Then
                        oSheet.Rows.Cells(Row, 8).Formula = mRs.Fields(7)
                        T6 = Val(T6) + Val(mRs.Fields(7))
                    ElseIf Col = 8 Then
                        oSheet.Rows.Cells(Row, 9).Formula = mRs.Fields(8)
                        T7 = Val(T7) + Val(mRs.Fields(8))
                    ElseIf Col = 9 Then
                        oSheet.Rows.Cells(Row, 10).Formula = mRs.Fields(9)
                        T8 = Val(T8) + Val(mRs.Fields(9))
                    ElseIf Col = 10 Then
                        oSheet.Rows.Cells(Row, 11).Formula = mRs.Fields(10)
                        T9 = Val(T9) + Val(mRs.Fields(10))
                    ElseIf Col = 11 Then
                        oSheet.Rows.Cells(Row, 12).Formula = mRs.Fields(11)
                        T10 = Val(T10) + Val(mRs.Fields(11))
                    ElseIf Col = 12 Then
                        oSheet.Rows.Cells(Row, 13).Formula = mRs.Fields(12)
                        T11 = Val(T11) + Val(mRs.Fields(12))
                    ElseIf Col = 13 Then
                        oSheet.Rows.Cells(Row, 14).Formula = mRs.Fields(13)
                        T12 = Val(T12) + Val(mRs.Fields(13))
                    ElseIf Col = 14 Then
                        oSheet.Rows.Cells(Row, 15).Formula = mRs.Fields(14)
                        T13 = Val(T13) + Val(mRs.Fields(14))
                    ElseIf Col = 15 Then
                        oSheet.Rows.Cells(Row, 16).Formula = mRs.Fields(15)
                        T14 = Val(T14) + Val(mRs.Fields(15))
                    ElseIf Col = 16 Then
                        oSheet.Rows.Cells(Row, 17).Formula = mRs.Fields(16)
                        T15 = Val(T15) + Val(mRs.Fields(16))
                    ElseIf Col = 17 Then
                        oSheet.Rows.Cells(Row, 18).Formula = mRs.Fields(17)
                        T16 = Val(T16) + Val(mRs.Fields(17))
                    ElseIf Col = 18 Then
                        oSheet.Rows.Cells(Row, 19).Formula = mRs.Fields(18)
                        T17 = Val(T17) + Val(mRs.Fields(18))
                    ElseIf Col = 19 Then
                        oSheet.Rows.Cells(Row, 20).Formula = mRs.Fields(19)
                        T18 = Val(T18) + Val(mRs.Fields(19))
                    ElseIf Col = 20 Then
                        oSheet.Rows.Cells(Row, 21).Formula = mRs.Fields(20)
                        T19 = Val(T19) + Val(mRs.Fields(20))
                    ElseIf Col = 21 Then
                        oSheet.Rows.Cells(Row, 22).Formula = mRs.Fields(21)
                        T20 = Val(T20) + Val(mRs.Fields(21))
                    ElseIf Col = 22 Then
                        oSheet.Rows.Cells(Row, 23).Formula = mRs.Fields(22)
                        T21 = Val(T21) + Val(mRs.Fields(22))
                    ElseIf Col = 23 Then
                        oSheet.Rows.Cells(Row, 24).Formula = mRs.Fields(23)
                        T22 = Val(T22) + Val(mRs.Fields(23))
                    ElseIf Col = 24 Then
                        oSheet.Rows.Cells(Row, 25).Formula = mRs.Fields(24)
                        T23 = Val(T23) + Val(mRs.Fields(24))
                    ElseIf Col = 25 Then
                        oSheet.Rows.Cells(Row, 26).Formula = mRs.Fields(25)
                        T24 = Val(T24) + Val(mRs.Fields(25))
                    ElseIf Col = 26 Then
                        oSheet.Rows.Cells(Row, 27).Formula = mRs.Fields(26)
                        T25 = Val(T25) + Val(mRs.Fields(26))
                    ElseIf Col = 27 Then
                        oSheet.Rows.Cells(Row, 28).Formula = mRs.Fields(27)
                        T26 = Val(T26) + Val(mRs.Fields(27))
                    ElseIf Col = 28 Then
                        oSheet.Rows.Cells(Row, 29).Formula = mRs.Fields(28)
                        T27 = Val(T27) + Val(mRs.Fields(28))
                    ElseIf Col = 29 Then
                        oSheet.Rows.Cells(Row, 30).Formula = mRs.Fields(29)
                        T28 = Val(T28) + Val(mRs.Fields(29))
                    ElseIf Col = 30 Then
                        oSheet.Rows.Cells(Row, 31).Formula = mRs.Fields(30)
                        T29 = Val(T29) + Val(mRs.Fields(30))
                    ElseIf Col = 31 Then
                        oSheet.Rows.Cells(Row, 32).Formula = mRs.Fields(31)
                        T30 = Val(T30) + Val(mRs.Fields(31))
                    ElseIf Col = 32 Then
                        oSheet.Rows.Cells(Row, 33).Formula = mRs.Fields(32)
                        T31 = Val(T31) + Val(mRs.Fields(32))
                    ElseIf Col = 33 Then
                        oSheet.Rows.Cells(Row, 34).Formula = mRs.Fields(33)
                        T32 = Val(T32) + Val(mRs.Fields(33))
                    ElseIf Col = 34 Then
                        oSheet.Rows.Cells(Row, 35).Formula = mRs.Fields(34)
                        T33 = Val(T33) + Val(mRs.Fields(34))
                    ElseIf Col = 35 Then
                        oSheet.Rows.Cells(Row, 36).Formula = mRs.Fields(35)
                        T34 = Val(T34) + Val(mRs.Fields(34))
                    ElseIf Col = 36 Then
                        oSheet.Rows.Cells(Row, 37).Formula = mRs.Fields(36)
                        T35 = Val(T35) + Val(mRs.Fields(36))
                    ElseIf Col = 37 Then
                        oSheet.Rows.Cells(Row, 38).Formula = mRs.Fields(37)
                        T36 = Val(T36) + Val(mRs.Fields(37))
                    ElseIf Col = 38 Then
                        oSheet.Rows.Cells(Row, 39).Formula = mRs.Fields(38)
                        T37 = Val(T37) + Val(mRs.Fields(38))
                    ElseIf Col = 39 Then
                        oSheet.Rows.Cells(Row, 40).Formula = mRs.Fields(39)
                        T38 = Val(T38) + Val(mRs.Fields(39))
                    ElseIf Col = 40 Then
                        oSheet.Rows.Cells(Row, 41).Formula = mRs.Fields(40)
                        T39 = Val(T39) + Val(mRs.Fields(40))
                    ElseIf Col = 41 Then
                        oSheet.Rows.Cells(Row, 42).Formula = mRs.Fields(41)
                        T40 = Val(T40) + Val(mRs.Fields(41))
                    End If
                    
                Next
                mRs.MoveNext
                mRows = Row + 1
            Next
            
            Row = Row + 1
            oSheet.Rows.Cells(Row, 1).Formula = "Total"
            oSheet.Rows.Cells(Row, 3).Formula = T1
            oSheet.Rows.Cells(Row, 4).Formula = T2
            oSheet.Rows.Cells(Row, 5).Formula = T3
            oSheet.Rows.Cells(Row, 6).Formula = T4
            oSheet.Rows.Cells(Row, 7).Formula = T5
            oSheet.Rows.Cells(Row, 8).Formula = T6
            oSheet.Rows.Cells(Row, 9).Formula = T7
            oSheet.Rows.Cells(Row, 10).Formula = T8
            oSheet.Rows.Cells(Row, 11).Formula = T9
            oSheet.Rows.Cells(Row, 12).Formula = T10
            oSheet.Rows.Cells(Row, 13).Formula = T11
            oSheet.Rows.Cells(Row, 14).Formula = T12
            oSheet.Rows.Cells(Row, 15).Formula = T13
            oSheet.Rows.Cells(Row, 16).Formula = T14
            oSheet.Rows.Cells(Row, 17).Formula = T15
            oSheet.Rows.Cells(Row, 18).Formula = T16
            oSheet.Rows.Cells(Row, 19).Formula = T17
            oSheet.Rows.Cells(Row, 20).Formula = T18
            oSheet.Rows.Cells(Row, 21).Formula = T19
            oSheet.Rows.Cells(Row, 22).Formula = T20
            oSheet.Rows.Cells(Row, 23).Formula = T21
            oSheet.Rows.Cells(Row, 24).Formula = T22
            oSheet.Rows.Cells(Row, 25).Formula = T23
            oSheet.Rows.Cells(Row, 26).Formula = T24
            oSheet.Rows.Cells(Row, 27).Formula = T25
            oSheet.Rows.Cells(Row, 28).Formula = T26
            oSheet.Rows.Cells(Row, 29).Formula = T27
            oSheet.Rows.Cells(Row, 30).Formula = T28
            oSheet.Rows.Cells(Row, 31).Formula = T29
            oSheet.Rows.Cells(Row, 32).Formula = T30
            oSheet.Rows.Cells(Row, 33).Formula = T31
            oSheet.Rows.Cells(Row, 34).Formula = T32
            oSheet.Rows.Cells(Row, 35).Formula = T33
            oSheet.Rows.Cells(Row, 36).Formula = T34
            oSheet.Rows.Cells(Row, 37).Formula = T35
            oSheet.Rows.Cells(Row, 38).Formula = T36
            oSheet.Rows.Cells(Row, 39).Formula = T37
            oSheet.Rows.Cells(Row, 40).Formula = T38
            oSheet.Rows.Cells(Row, 41).Formula = T39
            oSheet.Rows.Cells(Row, 42).Formula = T40

                        
            mRs.Close
            Unload Me
            OExcel.Visible = True
    
End Sub


Private Sub Form_Load()
    Dim user As String, pass As String
   'Call Main
    nTfat = nTfat
    'Server = "(Local)"
    Server = "208.91.198.174"
    DTPStart.Value = Now
    DTPEnd.Value = Now
    nTfat = "nature001"
    user = "nature001"
    pass = "nature001"
    
    mconnstr = "Provider=SQLOLEDB.1;User Id=" + user + ";Password=" + pass + ";server=" + Server + ";Initial Catalog=" + nTfat
    mConnData.CommandTimeout = 0
    mConnData.ConnectionString = mconnstr
    mConnData.Open
    
    'mConnData.Open ("Provider=SQLOLEDB.1;Uid=nature001;Password=nature001:Data Source=" & Server & ";Initial Catalog=" & nTfat & "")
    mRs.Open "Select * From TfatBranch", mConnData, adOpenDynamic, adLockReadOnly
    CmbComp.Clear
    Do While mRs.EOF <> True
        CmbComp.AddItem mRs!Name + " - " + mRs!code
        mRs.MoveNext
    Loop
    mRs.Close
    lblWait.Caption = ""
End Sub
