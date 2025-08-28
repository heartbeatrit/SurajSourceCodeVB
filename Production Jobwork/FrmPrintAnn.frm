VERSION 5.00
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmPrintAnn 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   2535
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   5895
   ControlBox      =   0   'False
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   2535
   ScaleWidth      =   5895
   Begin XButtons.XButton cmdexit 
      Height          =   375
      Left            =   5520
      TabIndex        =   3
      Top             =   0
      Width           =   390
      _ExtentX        =   688
      _ExtentY        =   661
      ForeColor       =   0
      ImageLeft       =   3
      Picture         =   "FrmPrintAnn.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2033748
   End
   Begin XButtons.XButton cmdPrint 
      Height          =   465
      Left            =   3600
      TabIndex        =   0
      Top             =   1995
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Print"
      Picture         =   "FrmPrintAnn.frx":055A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2033748
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   4680
      TabIndex        =   1
      Top             =   1995
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmPrintAnn.frx":0AB4
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2033748
   End
   Begin VB.Label lblchlnno 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "000001"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   2280
      TabIndex        =   10
      Top             =   600
      Width           =   630
   End
   Begin VB.Label lblchlndate 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "00/00/0000 "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   2280
      TabIndex        =   9
      Top             =   960
      Width           =   1050
   End
   Begin VB.Label lblparty 
      BackStyle       =   0  'Transparent
      Caption         =   "Party"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   480
      Left            =   840
      TabIndex        =   8
      Top             =   1320
      Width           =   9795
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Party"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   120
      TabIndex        =   7
      Top             =   1320
      Width           =   435
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Challan Date "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   120
      TabIndex        =   6
      Top             =   960
      Width           =   1140
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Subsidary Challan No."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   120
      TabIndex        =   5
      Top             =   600
      Width           =   1875
   End
   Begin VB.Label LblWait 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Please Wait..."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   240
      Left            =   720
      TabIndex        =   4
      Top             =   2160
      Visible         =   0   'False
      Width           =   1185
   End
   Begin VB.Shape Shape1 
      BackStyle       =   1  'Opaque
      Height          =   615
      Left            =   -240
      Top             =   1920
      Width           =   6375
   End
   Begin VB.Label lblheading 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Print Annexure VI"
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
      Height          =   240
      Left            =   120
      TabIndex        =   2
      Top             =   75
      Width           =   1740
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      Height          =   375
      Left            =   0
      Top             =   0
      Width           =   5895
   End
End
Attribute VB_Name = "FrmPrintAnn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mConnData As New ADODB.Connection, mConnTfat As New ADODB.Connection
Public mRs As New ADODB.Recordset
Public nTfat As String, Server As String, Database As String, msqlstr As String


Private Sub cmdcancel_Click()
    FrmSubCont.Enabled = False
    Unload FrmPrintAnn
End Sub

Private Sub cmdexit_Click()
    FrmSubCont.Enabled = True
    Unload FrmPrintAnn
    
End Sub

Private Sub cmdprint_Click()
    LblWait.Visible = True
    cmdPrint.Enabled = False
    cmdCancel.Enabled = False
    cmdexit.Enabled = False
    Dim OExcel As Excel.Application
            Dim oBook As Workbook
            Dim oSheet As Worksheet
            Dim sqlstring As String
            Set OExcel = CreateObject("Excel.Application")
            OExcel.Visible = False
            Set oBook = OExcel.Workbooks.Add
            'Add data to cells of the first worksheet in the new workbook
            Set oSheet = oBook.Worksheets(1)
            oSheet.Activate
            'oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
            
            oSheet.Range("B2:K2").Select
            Selection.Merge
            oSheet.Rows.Cells(2, 2).Formula = ""
            oSheet.Rows.Cells(2, 2).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(2, 2).Formula = "A N N E X U R E VI"
            oSheet.Range("B2:K2").Font.Size = "14"
            
            oSheet.Range("B3:K3").Select
            Selection.Merge
            oSheet.Rows.Cells(3, 2).Formula = ""
            oSheet.Rows.Cells(3, 2).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(3, 2).Formula = "Subsidiary Challan (in Original for Buyer)"
            
            oSheet.Range("B4:K4").Select
            Selection.Merge
            oSheet.Rows.Cells(4, 2).Formula = ""
            oSheet.Rows.Cells(4, 2).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(4, 2).Formula = "FOR SENDING GOODS IN PIECEMEAL"
            
            oSheet.Range("B6:K6").Select
            Selection.Merge
            oSheet.Rows.Cells(6, 2).Formula = ""
            oSheet.Rows.Cells(6, 2).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(6, 2).Formula = "Knack Packaging"
            oSheet.Range("B6:K6").Font.Size = "16"
            
            oSheet.Range("B7:K8").Select
            Selection.Merge
            oSheet.Rows.Cells(7, 2).Formula = ""
            oSheet.Rows.Cells(7, 2).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(7, 2).Formula = " PLOT NO. 58, OPP. AMRUT SPINTEX PVT. LTD. KHATRAJ - KALOL ROAD, KHATRAJ, TA. KALOL, DIST. GANDHINAGAR"
            oSheet.Range("B7:K8").WrapText = True
            
            oSheet.Range("B2:K8").Font.Bold = True
            oSheet.Range("B8:K8").VerticalAlignment = xlCenter
            oSheet.Range("B8:K8").Borders(xlBottom).LineStyle = xlContinuous

            oSheet.Range("B9:K10").Select
            Selection.Merge
            oSheet.Rows.Cells(9, 2).Formula = ""
            oSheet.Rows.Cells(9, 2).HorizontalAlignment = xlLeft
            oSheet.Rows.Cells(9, 2).Formula = " For Movemant of goods from Processor To Manufacture/Another Procesor in Piecemeal under Sub Rule 5a of Rule 4 Of CENVAT Credit Rules, 2002"
            oSheet.Range("B9:K10").WrapText = True
            
            oSheet.Rows.Cells(12, 8).Formula = " Subsidary Challan No : " + gSrl
            
            Dim mprt As String, mParty As String, mArea As String, mCity As String
            mprt = FindValue("select party from stock where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'")
            mParty = FindValue("select name from master where code='" + mprt + "'")
            mArea = FindValue("select area from AddressDetails where code='" + mprt + "' and sno='0'")
            mCity = FindValue("select City from AddressDetails where code='" + mprt + "' and sno='0'")
            
            oSheet.Rows.Cells(13, 2).Formula = " 1. Despatched To  :  "
            oSheet.Rows.Cells(13, 4).Formula = mParty
            oSheet.Rows.Cells(14, 4).Formula = FindValue("select Adrl1 from AddressDetails where code='" + mprt + "' and Sno='0' ")
            oSheet.Rows.Cells(15, 4).Formula = FindValue("select Adrl2 from AddressDetails where code='" + mprt + "' and Sno='0' ")
            oSheet.Rows.Cells(16, 4).Formula = FindValue("select Name from AreaMaster where code='" + Left(mArea, 6) + "'")
            oSheet.Rows.Cells(17, 4).Formula = FindValue("select Name from AreaMaster where code='" + Left(mCity, 6) + "'")
            
            oSheet.Range("B19:D20").Select
            Selection.Merge
            oSheet.Rows.Cells(19, 2).Formula = ""
            oSheet.Rows.Cells(19, 2).HorizontalAlignment = xlLeft
            oSheet.Rows.Cells(19, 2).VerticalAlignment = xlCenter
            oSheet.Rows.Cells(19, 2).Formula = " 2. Main Challan No. and Date : "
            
            Dim msrl As String, mBatch As String, mNarr1 As String
            Dim mStr1 As String, mStr2 As String, mStr3 As String, mStr4 As String, mStr5 As String, mStr6 As String, mStr7 As String
            
            msqlstr = "select * from stock where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
            
            Set mRs = Nothing
            mRs.Open msqlstr, CnnDatabase, adOpenStatic, adLockReadOnly
            
            Dim Row As Integer, Col As Integer, z As Integer
            Dim mRs1 As New ADODB.Recordset
            z = 0
            Do While mRs.EOF <> True
                mBatch = mRs.Fields("batch")
                msrl = FindValue("select Srl from stock where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='MAJ' and prefix='" + gPrefix + "' and Batch='" + mBatch + "' and Qty>0")
                msqlstr = ""
                msqlstr = "Select * from Stock where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='MAJ' and prefix='" + gPrefix + "' and Srl='" + msrl + "' and Qty<0"
                mRs1.Open msqlstr, CnnDatabase, adOpenStatic, adLockReadOnly
                Do While mRs1.EOF <> True
                    mNarr1 = mNarr1 + mRs1.Fields("Narr")
                    mRs1.MoveNext
                Loop
                    If mNarr1 <> "" Then
                        mStr1 = Left(mNarr1, 33)
                        mStr2 = Mid(mNarr1, 34, 33)
                        mStr3 = Mid(mNarr1, 67, 33)
                        mStr4 = Mid(mNarr1, 100, 33)
                        mStr5 = Mid(mNarr1, 133, 33)
                        mStr6 = Mid(mNarr1, 166, 33)
                    End If
                    mNarr1 = ""
                mRs1.Close
                
                mRs.MoveNext
            Loop
            mRs.Close
            
            
            Dim mStr As String
            If mStr1 <> "" Then
                mStr = mStr1
            End If
            If mStr2 <> "" Then
                mStr = mStr + "','" + mStr2
            End If
            If mStr3 <> "" Then
                mStr = mStr + "','" + mStr3
            End If
            If mStr4 <> "" Then
                mStr = mStr + "','" + mStr4
            End If
            If mStr5 <> "" Then
                mStr = mStr + "','" + mStr5
            End If
            If mStr6 <> "" Then
                mStr = mStr + "','" + mStr6
            End If
           
            
            Dim mChln1 As String, mChln2 As String, mChln3 As String, mChln4 As String, mChln5 As String, mChln6 As String
            If mStr1 <> "" Then
                oSheet.Rows.Cells(19, 5).HorizontalAlignment = xlCenter
                mChln1 = FindValue("select chlnnumber from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr1 + "' and qty>0")
                oSheet.Rows.Cells(19, 5).Formula = mChln1
                oSheet.Rows.Cells(20, 5).Formula = FindValue("select convert(varchar,chlnDate,103) from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr1 + "' and qty>0")
                oSheet.Rows.Cells(20, 5).Borders(xlTop).LineStyle = xlContinuous
            End If
            If mStr2 <> "" Then
                oSheet.Rows.Cells(19, 6).HorizontalAlignment = xlCenter
                mChln2 = FindValue("select chlnnumber from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr2 + "' and qty>0")
                oSheet.Rows.Cells(19, 6).Formula = mChln2
                oSheet.Rows.Cells(20, 6).Formula = FindValue("select convert(varchar,chlnDate,103) from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr2 + "' and qty>0")
                oSheet.Rows.Cells(20, 6).Borders(xlTop).LineStyle = xlContinuous
            End If
            If mStr3 <> "" Then
                oSheet.Rows.Cells(19, 7).HorizontalAlignment = xlCenter
                mChln3 = FindValue("select chlnnumber from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr3 + "' and qty>0")
                oSheet.Rows.Cells(19, 7).Formula = mChln3
                oSheet.Rows.Cells(20, 7).Formula = FindValue("select convert(varchar,chlnDate,103) from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr3 + "' and qty>0")
                oSheet.Rows.Cells(20, 7).Borders(xlTop).LineStyle = xlContinuous
            End If
            If mStr4 <> "" Then
                oSheet.Rows.Cells(19, 8).HorizontalAlignment = xlCenter
                mChln4 = FindValue("select chlnnumber from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr4 + "' and qty>0")
                oSheet.Rows.Cells(19, 8).Formula = mChln4
                oSheet.Rows.Cells(20, 8).Formula = FindValue("select convert(varchar,chlnDate,103) from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr4 + "' and qty>0")
                oSheet.Rows.Cells(20, 8).Borders(xlTop).LineStyle = xlContinuous
            End If
            If mStr5 <> "" Then
                oSheet.Rows.Cells(19, 9).HorizontalAlignment = xlCenter
                mChln5 = FindValue("select chlnnumber from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr5 + "' and qty>0")
                oSheet.Rows.Cells(19, 9).Formula = mChln5
                oSheet.Rows.Cells(20, 9).Formula = FindValue("select convert(varchar,chlnDate,103) from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr5 + "' and qty>0")
                oSheet.Rows.Cells(20, 9).Borders(xlTop).LineStyle = xlContinuous
            End If
            If mStr6 <> "" Then
                oSheet.Rows.Cells(19, 10).HorizontalAlignment = xlCenter
                mChln6 = FindValue("select chlnnumber from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr6 + "' and qty>0")
                oSheet.Rows.Cells(19, 10).Formula = mChln6
                oSheet.Rows.Cells(20, 10).Formula = FindValue("select convert(varchar,chlnDate,103) from stock where branch='" + gBranch + "' and yearcode+type+prefix+sno+srl='" + mStr6 + "' and qty>0")
                oSheet.Rows.Cells(20, 10).Borders(xlTop).LineStyle = xlContinuous
            End If
            
            Dim mTotQty As String, mUnit As String
            mTotQty = FindValue("select abs(sum(Qty)) from Stock where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'")
            mUnit = FindValue("select top 1 Unit from Stock where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'")
            oSheet.Rows.Cells(22, 2).Formula = " 3. Quantity Dispatched  :  "
            oSheet.Rows.Cells(22, 5).Formula = mTotQty + "  " + mUnit
            oSheet.Rows.Cells(23, 2).Formula = "     (in terms of length and / or weight)"
            
            oSheet.Rows.Cells(25, 3).Formula = "Main Ch.No"
            oSheet.Rows.Cells(25, 5).Formula = "Item Name"
            oSheet.Rows.Cells(25, 9).Formula = "Quantity"
            
            oSheet.Range("C25:C25").Font.Underline = True
            oSheet.Range("E25:E25").Font.Underline = True
            oSheet.Range("I25:I25").Font.Underline = True
            
            msqlstr = ""
            msqlstr = "select Abs(Qty) as Qty,I.Name as Name from stock Inner JOin Itemmaster I on I.code=Stock.Code where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='" + gType + "' and Stock.prefix='" + gPrefix + "' and srl='" + gSrl + "'"
            
            Set mRs = Nothing
            mRs.Open msqlstr, CnnDatabase, adOpenStatic, adLockReadOnly
            
            Dim mRow As String, TotQty As String
            mTotQty = 0
            Row = 25
            Col = 0
            mRow = Row
            z = 0
            For z = 0 To mRs.RecordCount
                z = z + 1
                For Col = 0 To mRs.Fields.Count
                    If Col = 0 Then
                        If z = 1 Then
                            oSheet.Rows.Cells(mRow + 1, 3).Formula = mChln1
                        ElseIf z = 3 Then
                            oSheet.Rows.Cells(mRow + 1, 3).Formula = mChln2
                        ElseIf z = 5 Then
                            oSheet.Rows.Cells(mRow + 1, 3).Formula = mChln3
                        ElseIf z = 7 Then
                            oSheet.Rows.Cells(mRow + 1, 3).Formula = mChln4
                        ElseIf z = 9 Then
                            oSheet.Rows.Cells(mRow + 1, 3).Formula = mChln5
                        ElseIf z = 11 Then
                            oSheet.Rows.Cells(mRow + 1, 3).Formula = mChln6
                        End If
                        oSheet.Rows.Cells(mRow + 1, 3).HorizontalAlignment = xlCenter
                    ElseIf Col = 1 Then
                        oSheet.Rows.Cells(mRow + 1, 5).Formula = mRs.Fields("Name")
                    ElseIf Col = 2 Then
                        oSheet.Rows.Cells(mRow + 1, 9) = mRs.Fields("Qty")
                        TotQty = Val(TotQty) + Val(mRs.Fields("Qty"))
                    End If
                Next
                mRs.MoveNext
                mRow = Row + 1
            Next
            mRs.Close
            
            oSheet.Rows.Cells(mRow + 2, 8).Formula = "Total"
            oSheet.Rows.Cells(mRow + 2, 9).Formula = Val(TotQty)
            oSheet.Rows.Cells(mRow + 2, 9).Borders(xlTop).LineStyle = xlContinuous
            oSheet.Rows.Cells(mRow + 2, 10).Formula = mUnit
            
            mRow = mRow + 3
            oSheet.Rows.Cells(mRow + 1, 2).Formula = " 4. Nature of Processing Done : " + FindValue("select F004 from AddonIs where Branch='" + gBranch + "' and Yearcode='" + gYearcode + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and srl='" + gSrl + "'")
            
            mRow = mRow + 3
            oSheet.Rows.Cells(mRow + 1, 2).Formula = " 5. Quantity left in balance :"
            oSheet.Rows.Cells(mRow + 2, 2).Formula = "     (in terms of length and / or weight)"
            
            oSheet.Rows.Cells(mRow + 3, 3).Formula = "Main Ch.No"
            oSheet.Rows.Cells(mRow + 3, 5).Formula = "Item Name"
            oSheet.Rows.Cells(mRow + 3, 8).Formula = "O/B"
            oSheet.Rows.Cells(mRow + 3, 9).Formula = "Issue"
            oSheet.Rows.Cells(mRow + 3, 10).Formula = "Balance"
            
            oSheet.Rows.Cells(mRow + 3, 3).Font.Underline = True
            oSheet.Rows.Cells(mRow + 3, 5).Font.Underline = True
            oSheet.Rows.Cells(mRow + 3, 8).Font.Underline = True
            oSheet.Rows.Cells(mRow + 3, 9).Font.Underline = True
            oSheet.Rows.Cells(mRow + 3, 10).Font.Underline = True
            
            Dim msqlstr1 As String, mDate As String
            msqlstr = ""
            msqlstr = "select ChlnNumber as ChlnNumber,abs(Qty) as Qty,i.Name as Name,convert(varchar,Docdate,103) as Docdate,'' as b from stock inner join ItemMaster i on i.Code=stock.code where Branch='ho' and YearCode+type+stock.Prefix+Sno+Srl in ('" + mStr + "') order by Stock.TouchValue "
            msqlstr1 = "select Abs(Qty) as Qty from stock where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='" + gType + "' and Stock.prefix='" + gPrefix + "' and srl='" + gSrl + "'"
            
            Set mRs = Nothing
            mRs.Open msqlstr, CnnDatabase, adOpenStatic, adLockReadOnly
            mRs1.Open msqlstr1, CnnDatabase, adOpenStatic, adLockReadOnly
            
            mRow = mRow + 3
            Col = 0
            z = 0
            If mRs.EOF <> True Then
                For z = 0 To mRs.RecordCount - 1
                    For Col = 0 To mRs.Fields.Count - 1
                        If Col = 0 Then
                            oSheet.Rows.Cells(mRow + 1, 3).Formula = mRs!ChlnNumber
                            oSheet.Rows.Cells(mRow + 1, 3).HorizontalAlignment = xlCenter
                        ElseIf Col = 1 Then
                            oSheet.Rows.Cells(mRow + 1, 5).Formula = mRs!Name
                        ElseIf Col = 2 Then
                            oSheet.Rows.Cells(mRow + 1, 8).Formula = mRs!Qty
                        ElseIf Col = 3 Then
                            oSheet.Rows.Cells(mRow + 1, 9).Formula = mRs1!Qty
                        ElseIf Col = 4 Then
                            oSheet.Rows.Cells(mRow + 1, 10).Formula = Val(mRs!Qty) - Val(mRs1!Qty)
                            mDate = mRs!Docdate
                        End If
                    Next
                    mRs.MoveNext
                    mRs1.MoveNext
                    mRow = mRow + 1
                Next
                
            End If
            oSheet.Range("B11:K50").Font.Size = 10.5
            
            
            mRow = mRow + 6
            oSheet.Rows.Cells(51, 2).Formula = " Place : Khatraj"
            oSheet.Rows.Cells(51, 8).Formula = "    Knack Packaging"
            oSheet.Rows.Cells(52, 2).Formula = " Date : " + mDate
            oSheet.Rows.Cells(54, 8).Formula = "Signature of the Processor"
            
            oSheet.Range("B51:B52").Font.Size = 11
            oSheet.Range("B51:B52").Font.Bold = True
            
            oSheet.Range("I51:H51").Font.Size = 14
            oSheet.Range("I51:H51").Font.Bold = True
            
            oSheet.Range("I54:H54").Font.Size = 11
            oSheet.Range("I54:h54").Font.Bold = True
            
            mRs.Close
            mRs1.Close
            
            oSheet.Range("B1:B55").Borders(xlOutline).LineStyle = xlContinuous
            oSheet.Range("B55:K55").Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Range("K1:K55").Borders(xlRight).LineStyle = xlContinuous
            oSheet.Range("B1:K1").Borders(xlTop).LineStyle = xlContinuous
            
            
            
            oSheet.PageSetup.Zoom = 90
            oSheet.PageSetup.Orientation = xlPortrait
            oSheet.PageSetup.PaperSize = xlPaperA4
            
            oSheet.Range("A1:A1000").ColumnWidth = 0.8
'            oSheet.Range("B12:B1000").ColumnWidth = 25.14
'            oSheet.Range("C12:C1000").ColumnWidth = 11.71
'            oSheet.Range("D12:D1000").ColumnWidth = 14.14
            oSheet.Range("E12:E1000").ColumnWidth = 9.43
            oSheet.Range("F12:F1000").ColumnWidth = 9.43
            oSheet.Range("G12:G1000").ColumnWidth = 9.43
            oSheet.Range("H12:H1000").ColumnWidth = 9.43
            oSheet.Range("I12:I1000").ColumnWidth = 9.43
            oSheet.Range("J12:J1000").ColumnWidth = 9.43
            oSheet.Range("K1:K1000").ColumnWidth = 5.14
            oSheet.Range("L1:L1000").ColumnWidth = 0.8
            OExcel.Visible = True
            
            ' for excel lock
            oBook.Protect
            oSheet.Protect
        
            FrmSubCont.Enabled = True
            Unload FrmPrintAnn
End Sub

Private Sub Form_Load()
    formcenter Me
    Dim mprt As String
    lblchlnno = gSrl
    lblchlndate = FindValue("select convert(varchar,docdate,103) as docdate from stock where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and srl='" + gSrl + "'")
    mprt = FindValue("select party from stock where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'")
    lblparty = FindValue("select name from master where code='" + mprt + "'")
    
End Sub

