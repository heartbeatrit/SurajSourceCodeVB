VERSION 5.00
Begin VB.Form FrmEmpFNF 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5145
   ClientLeft      =   3765
   ClientTop       =   1260
   ClientWidth     =   7785
   DrawMode        =   2  'Blackness
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmEmpFnF.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "frmEmpFnF.frx":000C
   ScaleHeight     =   5145
   ScaleWidth      =   7785
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox CmbParty 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1800
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   2760
      Width           =   4335
   End
   Begin VB.CommandButton CmdGenerate 
      Appearance      =   0  'Flat
      Caption         =   "&Generate"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   5640
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   4320
      Width           =   1575
   End
   Begin VB.ComboBox CmbBranch 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   2160
      Width           =   2295
   End
   Begin VB.ComboBox CmbComp 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1680
      Width           =   4215
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   975
      Left            =   360
      Picture         =   "frmEmpFnF.frx":11BA1
      ScaleHeight     =   945
      ScaleWidth      =   2295
      TabIndex        =   4
      Top             =   240
      Width           =   2325
   End
   Begin VB.PictureBox OBRT12SUP 
      Height          =   375
      Left            =   7560
      ScaleHeight     =   315
      ScaleWidth      =   1995
      TabIndex        =   2
      Top             =   6240
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Employee Name"
      Height          =   255
      Left            =   360
      TabIndex        =   9
      Top             =   2760
      Width           =   1215
   End
   Begin VB.Label LblBranch 
      BackStyle       =   0  'Transparent
      Caption         =   "Branch"
      Height          =   255
      Left            =   360
      TabIndex        =   8
      Top             =   2160
      Width           =   855
   End
   Begin VB.Label lblcomp 
      BackStyle       =   0  'Transparent
      Caption         =   "Company"
      Height          =   255
      Left            =   360
      TabIndex        =   7
      Top             =   1680
      Width           =   855
   End
   Begin VB.Label Label10 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Full and Final Account Statement"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   495
      Left            =   2760
      TabIndex        =   3
      Top             =   840
      Width           =   5055
   End
End
Attribute VB_Name = "FrmEmpFNF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public ICode As String, gKnack As String, gArt As String
Public PGroup As String, mRec As New ADODB.Recordset
Public Cnn As New ADODB.Connection
Public mnTfatSet As String
Public mServer As String, mNature As String
Public gBranch As String
Public cnndatabase As New ADODB.Connection

Private Sub CmbBranch_LostFocus()
    Dim mRs As New ADODB.Recordset
    mRs.Open "Select Empid as Code,EName+' '+EFName+' '+ESName as Name From Employee Where Branch ='" + CmbBranch.Text + "' And Status<>'W' Order By Name", cnndatabase, adOpenDynamic, adLockReadOnly
    CmbParty.Clear
    Do While mRs.EOF <> True
        CmbParty.AddItem mRs!Name + "-" + mRs!Code
        mRs.MoveNext
    Loop
    mRs.Close
End Sub

Private Sub CmbComp_LostFocus()
Dim mRs As New ADODB.Recordset
mRs.Open "Select Code As Branch From " + mnTfatSet + ".dbo.TfatBranch Where compCode='" & Mid(CmbComp.Text, 1, 3) & "' Order by Name+'-'+Code", cnndatabase, adOpenDynamic, adLockReadOnly
CmbBranch.Clear
Do While mRs.EOF <> True
    CmbBranch.AddItem mRs.Fields(0)
    mRs.MoveNext
Loop
mRs.Close
End Sub

Private Sub CmdGenerate_Click()
    
    If FindValue("Select Name From Sysobjects Where Name = 'Tmptable'") <> "" Then
        cnndatabase.Execute "Drop table TmpTable"
    End If
    If FindValue("Select Name From Sysobjects Where Name = 'Tmptable1'") <> "" Then
        cnndatabase.Execute "Drop table TmpTable1"
    End If
    
    Dim mstr As String

    Dim Abc As New ADODB.Recordset
    Abc.Open "Select Employee.Empid as Id,* from Employee inner join AddonMas On Employee.Empid = AddonMas.Empid  Where Employee.Empid = '" + Right(CmbParty.Text, 6) + "' And branch = '" + CmbBranch.Text + "'", cnndatabase, adOpenDynamic, adLockReadOnly
    If Abc.EOF <> True Then

                 Dim OExcel As Excel.Application
                 Dim oBook As Workbook
                 Dim oSheet As Worksheet
                 Dim SqlString As String
                 Set OExcel = CreateObject("Excel.Application")
                 OExcel.Visible = True
                 Set oBook = OExcel.Workbooks.Add
            
                 Set oSheet = oBook.Worksheets(1)
                 oSheet.Activate
                 Dim mComp As String
                 mComp = Mid(CmbComp.Text, 5, Len(CmbComp.Text) - 1)
                 oSheet.Cells(1, 1) = mComp
                 oSheet.Cells(1, 1).Font.Size = 15
                 oSheet.Cells(1, 1).Font.Bold = True
                 oSheet.Cells(1, 1).HorizontalAlignment = xlLeft
                 Dim mparty As String
                 mparty = Left(CmbParty.Text, Len(CmbParty.Text) - 7)
                 
                 oSheet.Cells(1, 6) = "Employee Statement Of Full And Final Account "
                 oSheet.Cells(1, 6).Font.Size = 11
                 oSheet.Cells(1, 6).Font.Bold = True
                 oSheet.Cells(1, 6).HorizontalAlignment = xlLeft
                 
                 oSheet.Cells(3, 1) = "ERP NO :-"
                 oSheet.Cells(3, 1).Font.Size = 11
                 oSheet.Cells(3, 1).Font.Bold = False
                 oSheet.Cells(3, 3) = Abc!ID
                 oSheet.Cells(3, 3).Font.Size = 11
                 oSheet.Cells(3, 3).Font.Bold = False
                 oSheet.Cells(3, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(3, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(3, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(3, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(3, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Cells(3, 8) = "Date :-"
                 oSheet.Cells(3, 8).Font.Size = 11
                 oSheet.Cells(3, 8).Font.Bold = False
                 
                 oSheet.Cells(3, 10) = Format(Now, "DD-MMM-YYYY")
                 oSheet.Cells(3, 10).Font.Size = 11
                 oSheet.Cells(3, 10).Font.Bold = False
                 oSheet.Cells(3, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Cells(5, 1) = "NAME :-"
                 oSheet.Cells(5, 1).Font.Size = 11
                 oSheet.Cells(5, 1).Font.Bold = False
                 oSheet.Cells(5, 3) = Abc!ename + " " + Abc!EFName + " " + Abc!ESName
                 oSheet.Cells(5, 3).Font.Size = 11
                 oSheet.Cells(5, 3).Font.Bold = False
                 oSheet.Cells(5, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(5, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(5, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(5, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(5, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(5, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(5, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(5, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 
                 oSheet.Cells(7, 1) = "Location :-"
                 oSheet.Cells(7, 1).Font.Size = 11
                 oSheet.Cells(7, 1).Font.Bold = False
                 oSheet.Cells(7, 3) = Abc!F003
                 oSheet.Cells(7, 3).Font.Size = 11
                 oSheet.Cells(7, 3).Font.Bold = False
                 oSheet.Cells(7, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(7, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Cells(7, 5) = "Department :-"
                 oSheet.Cells(7, 5).Font.Size = 11
                 oSheet.Cells(7, 5).Font.Bold = False
                 oSheet.Cells(7, 5).HorizontalAlignment = xlLeft
                 oSheet.Cells(7, 6).HorizontalAlignment = xlLeft
                 
                 Dim mDepartment As String
                 
                 mDepartment = FindValue("Select Dept From Dept where branch='" + CmbBranch.Text + "' and Deptno ='" + Abc!Deptno + "'")
                 oSheet.Cells(7, 6) = mDepartment
                 oSheet.Cells(7, 6).Font.Size = 11
                 oSheet.Cells(7, 6).Font.Bold = False
                 oSheet.Cells(7, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(7, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 Dim mdydiv As String
                 mdydiv = Abc!F007
                 oSheet.Cells(7, 8) = "Division :-"
                 oSheet.Cells(7, 8).Font.Size = 11
                 oSheet.Cells(7, 8).Font.Bold = False
                 oSheet.Cells(7, 10) = mdydiv
                 oSheet.Cells(7, 10).Font.Size = 11
                 oSheet.Cells(7, 10).Font.Bold = False
                 oSheet.Cells(7, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(7, 8).HorizontalAlignment = xlLeft
                 oSheet.Cells(7, 10).HorizontalAlignment = xlLeft
                 
                 Dim mPost As String
                 
                 mPost = FindValue("Select Post From Post where branch='" + CmbBranch.Text + "' and  Postno ='" + Abc!Postno + "'")
                 
                 oSheet.Cells(9, 1) = "Post :-"
                 oSheet.Cells(9, 1).Font.Size = 11
                 oSheet.Cells(9, 1).Font.Bold = False
                 oSheet.Cells(9, 3) = mPost
                 oSheet.Cells(9, 3).Font.Size = 11
                 oSheet.Cells(9, 3).Font.Bold = False
                 oSheet.Cells(9, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(9, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Cells(9, 5) = "Basic Salary :-"
                 oSheet.Cells(9, 5).Font.Size = 11
                 oSheet.Cells(9, 5).Font.Bold = False
                 
                 oSheet.Cells(9, 6).Font.Size = 11
                 oSheet.Cells(9, 6).Font.Bold = False
                 oSheet.Cells(9, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(9, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
                    
                 oSheet.Cells(9, 8) = "Gross Salary :-"
                 oSheet.Cells(9, 8).Font.Size = 11
                 oSheet.Cells(9, 8).Font.Bold = False
                 oSheet.Cells(9, 10) = Abc!Basic
                 oSheet.Cells(9, 10).Font.Size = 11
                 oSheet.Cells(9, 10).Font.Bold = False
                 oSheet.Cells(9, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(9, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Cells(11, 1) = "Date of Joining :-"
                 oSheet.Cells(11, 1).Font.Size = 11
                 oSheet.Cells(11, 1).Font.Bold = False
                 oSheet.Cells(11, 3) = Format(Abc!DOJ, "DD-MMM-YYYY")
                 oSheet.Cells(11, 3).Font.Size = 11
                 oSheet.Cells(11, 3).Font.Bold = False
                 oSheet.Cells(11, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Cells(11, 8) = "Date of Leaving :-"
                 oSheet.Cells(11, 8).Font.Size = 11
                 oSheet.Cells(11, 8).Font.Bold = False
                 oSheet.Cells(11, 10) = Format(Abc!DOl, "DD-MMM-YYYY")
                 oSheet.Cells(11, 10).Font.Size = 11
                 oSheet.Cells(11, 10).Font.Bold = False
                 oSheet.Cells(11, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Columns("A").ColumnWidth = 5.29
                 oSheet.Columns("B").ColumnWidth = 11.14
                 oSheet.Columns("C").ColumnWidth = 10.71
                 oSheet.Columns("D").ColumnWidth = 11.8
                 oSheet.Columns("E").ColumnWidth = 13.86
                 oSheet.Columns("F").ColumnWidth = 13
                 oSheet.Columns("G").ColumnWidth = 7.29
                 oSheet.Columns("H").ColumnWidth = 8.86
                 oSheet.Columns("I").ColumnWidth = 8
                 oSheet.Columns("J").ColumnWidth = 10
                 
                 oSheet.PageSetup.LeftMargin = 0.35
                 oSheet.PageSetup.RightMargin = 0.13
                 oSheet.PageSetup.HeaderMargin = 0.54
                 oSheet.PageSetup.CenterHorizontally = True
                  
                 oSheet.Cells(13, 1) = "CREDIT"
                 oSheet.Cells(13, 1).Font.Size = 11
                 oSheet.Cells(13, 1).Font.Bold = True
                 
                 oSheet.Cells(14, 1) = "Sr No."
                 oSheet.Cells(15, 1) = "1"
                 
                 oSheet.Range("A15:A17").Select
                 Selection.Merge
                 
                 oSheet.Cells(14, 1).HorizontalAlignment = xlCenter
                 oSheet.Cells(14, 1).VerticalAlignment = xlCenter
                 oSheet.Cells(14, 2) = "Desription"
                 oSheet.Cells(14, 2).HorizontalAlignment = xlCenter
                 oSheet.Cells(14, 2).VerticalAlignment = xlCenter
                 
                 oSheet.Cells(14, 10) = "Amount"
                 oSheet.Cells(14, 10).HorizontalAlignment = xlCenter
                 oSheet.Cells(14, 10).VerticalAlignment = xlCenter
                 
                 oSheet.Cells(15, 2) = "Current Month Salary"
                 oSheet.Cells(15, 4) = "Month :- " + CStr(MonthName(Month(Abc!DOl)))
                 oSheet.Cells(15, 2).HorizontalAlignment = xlLeft
                 oSheet.Cells(15, 4).HorizontalAlignment = xlLeft
                 oSheet.Cells(15, 6) = "Year :- " + CStr(Year(Abc!DOl))
                 oSheet.Cells(15, 7) = "Day :- " + CStr(Day(Abc!DOl) - 1)
                 oSheet.Cells(15, 6).HorizontalAlignment = xlLeft
                 oSheet.Cells(15, 7).HorizontalAlignment = xlLeft
                 
                 
                 oSheet.Cells(16, 2) = "PF Base Basic"
                 oSheet.Cells(16, 2).WrapText = True
                 oSheet.Cells(16, 3) = "Basic"
                 oSheet.Cells(16, 4) = "H.R.A."
                 oSheet.Cells(16, 5) = "Conve."
                 oSheet.Cells(16, 6) = "Medical"
                 oSheet.Cells(16, 7) = "WA"
                 oSheet.Cells(16, 8) = "Others"
                 oSheet.Cells(16, 9) = "Total"
                 
                   Dim mTdays  As String
                 mTdays = Day(DateAdd("m", 1, Now - Day(Now) + 1) - 1)
                 Dim mRecordSet As New ADODB.Recordset
                 
                 
                 
                 Dim LeaveDays As Double, Presentday As Double, PublicHoliday As Double
                 Dim WeekHoliday As Double, MonthDays As Double, absent As Double
                 Dim x As Integer
                 x = 1
                            LeaveDays = 0
                            Presentday = Val(Day(Abc!DOl) - 1)
                            PublicHoliday = 0
                            WeekHoliday = 0
                            MonthDays = mTdays
                 
                            absent = Val(MonthDays) - Val(Presentday)
                            
                            mRecordSet.Open "Select * from EmpAllowDeduct where Branch ='" & CmbBranch.Text & "' and Type=1 And Empid ='" + Abc!ID + "' order by Code", cnndatabase, adOpenKeyset, adLockReadOnly
                            Dim mTotalAllow As Double
                            mTotalAllow = 0
                            If mRecordSet.EOF <> True Then
                                Do While mRecordSet.EOF <> True
                                    Dim mEq As String
                                    mEq = mRecordSet!Equation
                                    If InStr(1, UCase(mEq), "LEAVEDAYS") <> 0 Then
                                        mEq = Replace(UCase(mEq), "LEAVEDAYS", LeaveDays)
                                    End If
                                    If InStr(1, UCase(mEq), "PRESENTDAY") <> 0 Then
                                        mEq = Replace(UCase(mEq), "PRESENTDAY", Presentday)
                                    End If
                                    If InStr(1, UCase(mEq), "PUBLICHOLIDAY") <> 0 Then
                                        mEq = Replace(UCase(mEq), "PUBLICHOLIDAY", PublicHoliday)
                                    End If
                                    If InStr(1, UCase(mEq), "WEEKHOLIDAY") <> 0 Then
                                        mEq = Replace(UCase(mEq), "WEEKHOLIDAY", WeekHoliday)
                                    End If
                                    If InStr(1, UCase(mEq), "HOLIDAYS") <> 0 Then
                                        mEq = Replace(UCase(mEq), "HOLIDAYS", 0)
                                    End If
                                    If InStr(1, UCase(mEq), "MONTHDAYS") <> 0 Then
                                        mEq = Replace(UCase(mEq), "MONTHDAYS", MonthDays)
                                    End If
                                    If InStr(1, UCase(mEq), "BASIC") <> 0 Then
                                        mEq = Replace(UCase(mEq), "BASIC", Abc!Basic)
                                    End If
                                    
                                    If InStr(1, UCase(mEq), "V1") <> 0 Then
                                        mEq = Replace(UCase(mEq), "V1", 0)
                                    End If
                                    
                                    If InStr(1, UCase(mEq), "-V4") <> 0 Then
                                        mEq = Replace(UCase(mEq), "-V4", 0)
                                    End If
                                    Dim mBasic As Double
                                    Dim mAmt As Double
                                    
                                    mAmt = FindValue("Select " + mEq + "")
                                    If x = 1 Then
                                        oSheet.Cells(9, 6) = mAmt
                                        mBasic = mAmt
                                        mTotalAllow = mTotalAllow + Val(mAmt)
                                        oSheet.Cells(17, 2) = Format(Round(mAmt, 0), "########")
                                        oSheet.Cells(17, 3) = Format(Round(mAmt, 0), "########")
                                    ElseIf x = 2 Then
                                        oSheet.Cells(17, 4) = Format(Round(mAmt, 0), "########")
                                         mTotalAllow = mTotalAllow + Val(mAmt)
                                    ElseIf x = 3 Then
                                        oSheet.Cells(17, 5) = Format(Round(mAmt, 0), "########")
                                         mTotalAllow = mTotalAllow + Val(mAmt)
                                    ElseIf x = 5 Then
                                        oSheet.Cells(17, 6) = Format(Round(mAmt, 0), "########")
                                         mTotalAllow = mTotalAllow + Val(mAmt)
                                    ElseIf x = 6 Then
                                        oSheet.Cells(17, 7) = Format(Round(mAmt, 0), "########")
                                         mTotalAllow = mTotalAllow + Val(mAmt)
                                    ElseIf x = 7 Then
                                        oSheet.Cells(17, 8) = Format(Round(mAmt, 0), "########")
                                         mTotalAllow = mTotalAllow + Val(mAmt)
                                    End If
                                    x = x + 1
                                    mRecordSet.MoveNext
                        Loop
                 End If
                 mRecordSet.Close
                    
                 oSheet.Cells(17, 9).Formula = "=Sum(C17:H17)"
                 oSheet.Cells(17, 10).Formula = "=Sum(C17:H17)"
                 Dim mPfAmtEmp As Double, mPFAmtComp As Double
                 Dim mTotalDed As Double
                 mTotalDed = 0
                 mRecordSet.Open "Select * from " + mnTfatSet + ".dbo.TfatCompInfo", cnndatabase, adOpenDynamic, adLockReadOnly
                            If mRecordSet.EOF <> True Then
                                Do While mRecordSet.EOF <> True
                                    If mBasic > mRecordSet.Fields("PfUpLimit") Then
                                        mPfAmtEmp = 1800
                                        mPFAmtComp = 1800
                                    Else
                                        mPfAmtEmp = Round(mBasic * Val(mRecordSet.Fields("PfEmp")) / 100, 2)
                                        mPFAmtComp = Round(mBasic * Val(mRecordSet.Fields("PfComp")) / 100, 2)
                                    End If
                                    mTotalDed = mTotalDed + Val(mPfAmtEmp)
                                    mRecordSet.MoveNext
                                Loop
                            End If
                mRecordSet.Close
                If FindValue("Select Isnull(PfAppl,0) From Employee Where Empid = " & Abc!ID & " And Branch = '" + CmbBranch.Text + "'") = "1" Then
                        oSheet.Cells(29, 10) = Format(Round(mPfAmtEmp, 0), "########")
                End If
                Dim mESICEmp As Double, mESICComp As Double
                mRecordSet.Open "Select * from " + mnTfatSet + ".dbo.TfatCompInfo", cnndatabase, adOpenDynamic, adLockReadOnly
                            If mRecordSet.EOF <> True Then
                                Do While mRecordSet.EOF <> True
                                    If mBasic >= mRecordSet.Fields("ESICLow") Then
                                        mESICEmp = mBasic * Val(mRecordSet.Fields("ESICEmp")) / 100
                                        mESICComp = mBasic * Val(mRecordSet.Fields("ESICComp")) / 100
                                        mTotalDed = mTotalDed + Val(mESICEmp)
                                    End If
                                    mRecordSet.MoveNext
                                Loop
                            End If
                mRecordSet.Close
                
                            
                If FindValue("Select Isnull(ESICAppl,0) From Employee Where Empid = " & Abc!ID & " And Branch = '" + CmbBranch.Text + "'") = "1" Then
                        oSheet.Cells(28, 10) = Format(Round(mESICEmp, 0), "########")
                        
                End If
                Dim mNetsalary As Double
                Dim mPTax As Double
                mRecordSet.Open "Select * from PfMaster Where Branch = '" + CmbBranch.Text + "' And Statecode = '025' Order By Pfcode", cnndatabase, adOpenDynamic, adLockReadOnly
                        If mRecordSet.EOF <> True Then
                                Do While mRecordSet.EOF <> True
                                    If mTotalAllow <= mRecordSet.Fields("HighPf") And mTotalAllow >= mRecordSet.Fields("LowPf") Then
                                        mPTax = mRecordSet.Fields("ProfAmt")
                                        mTotalDed = mTotalDed + Val(mPTax)
                                    End If
                                    
                                    mRecordSet.MoveNext
                                Loop
                        End If
                mRecordSet.Close
                
                If FindValue("Select Isnull(ProfAppl,0) From Employee Where Empid = " & Abc!ID & " And Branch = '" + CmbBranch.Text + "'") = "1" Then
                    oSheet.Cells(30, 10) = Format(Round(mPTax, 0), "########")
                End If
                            
                mNetsalary = Val(mTotalAllow) - Val(mTotalDed)
                oSheet.Cells(28, 2) = "Other ESIC " + CStr(Left(MonthName(Month(Abc!DOl)), 3) + "-" + CStr(Year(Abc!DOl))) + "Gross Salary : " + CStr(mNetsalary)
                
                 
                 
                 oSheet.Range("A14:J14").Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Range("A14:J14").Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Range("A14:J14").Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Range("A14:J14").Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Range("A16:A16").Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Range("A16:A16").Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Range("A16:A16").Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Range("A16:A16").Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Range("B16:B16").Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Range("B16:B16").Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Range("B16:B16").Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Range("B16:B16").Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Range("C16:C16").Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Range("C16:C16").Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Range("C16:C16").Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Range("C16:C16").Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Range("D16:D16").Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Range("D16:D16").Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Range("D16:D16").Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Range("D16:D16").Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Range("E16:E16").Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Range("E16:E16").Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Range("E16:E16").Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Range("E16:E16").Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Range("F16:F16").Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Range("F16:F16").Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Range("F16:F16").Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Range("F16:F16").Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Range("G16:G16").Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Range("G16:G16").Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Range("G16:G16").Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Range("G16:G16").Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Range("H16:H16").Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Range("H16:H16").Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Range("H16:H16").Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Range("H16:H16").Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Range("I16:I16").Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Range("I16:I16").Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Range("I16:I16").Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Range("I16:I16").Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Range("J16:J16").Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Range("J16:J16").Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Range("J16:J16").Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Range("J16:J16").Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 
                 oSheet.Range("A17:A17").Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Range("A17:A17").Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Range("A17:A17").Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Range("A17:A17").Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Range("B17:B17").Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Range("B17:B17").Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Range("B17:B17").Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Range("B17:B17").Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Range("C17:C17").Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Range("C17:C17").Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Range("C17:C17").Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Range("C17:C17").Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Range("D17:D17").Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Range("D17:D17").Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Range("D17:D17").Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Range("D17:D17").Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Range("E17:E17").Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Range("E17:E17").Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Range("E17:E17").Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Range("E17:E17").Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Range("F17:F17").Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Range("F17:F17").Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Range("F17:F17").Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Range("F17:F17").Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Range("G17:G17").Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Range("G17:G17").Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Range("G17:G17").Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Range("G17:G17").Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Range("H17:H17").Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Range("H17:H17").Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Range("H17:H17").Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Range("H17:H17").Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Range("I17:I17").Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Range("I17:I17").Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Range("I17:I17").Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Range("I17:I17").Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Range("J17:J17").Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Range("J17:J17").Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Range("J17:J17").Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Range("J17:J17").Borders(xlEdgeBottom).LineStyle = xlContinuous

                 
                 
                 oSheet.Cells(15, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(15, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(15, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(15, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
                 oSheet.Cells(14, 2).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(15, 2).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(16, 2).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(17, 2).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(14, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(15, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(16, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(17, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 
                 oSheet.Cells(15, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(15, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(15, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(15, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Cells(15, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(15, 9).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(15, 9).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(15, 9).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
                 oSheet.Cells(18, 1) = "2"
                 oSheet.Cells(18, 2) = "Balance PL"
                 Dim mPl As String
                 mPl = FindValue("Select balance From Employeeleave where branch = '" + CmbBranch.Text + "' And empid = '" + Abc!ID + "' Order By fromdate desc")
                 oSheet.Cells(18, 3) = mPl
                 oSheet.Cells(18, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(18, 4) = "Days"
                 oSheet.Cells(18, 5) = ""
                 oSheet.Cells(18, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(18, 6) = "Year "
                 oSheet.Cells(18, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(18, 7) = Year(Abc!DOl)
                 oSheet.Cells(18, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(18, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(18, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(18, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
               
                 
                 oSheet.Cells(18, 10).Formula = Val(Val(Abc!Basic) / Val(mTdays)) * Val(mPl)
                 oSheet.Cells(18, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(18, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(18, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(18, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
                 oSheet.Cells(19, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(19, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(19, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(19, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
                 oSheet.Cells(19, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(19, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(19, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(19, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
                 oSheet.Cells(20, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(20, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(20, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(20, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
                 oSheet.Cells(20, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(20, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(20, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(20, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
                 oSheet.Cells(21, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(21, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(21, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(21, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
                 oSheet.Cells(21, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(21, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(21, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(21, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
                 oSheet.Cells(22, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(22, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(22, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(22, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
                 oSheet.Cells(18, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(18, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(18, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(18, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(18, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(18, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(18, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(18, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(18, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(18, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                  
                 oSheet.Cells(19, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(19, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(19, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(19, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(19, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(19, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(19, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(19, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(19, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(19, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Cells(20, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(20, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(20, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(20, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(20, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(20, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(20, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(20, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(20, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(20, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Cells(21, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(21, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(21, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(21, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(21, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(21, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(21, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(21, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(21, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(21, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Cells(22, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(22, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(22, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(22, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(22, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(22, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(22, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(22, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(22, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(22, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Cells(19, 1) = "3"
                 oSheet.Cells(19, 2) = "Gratuity of"
                 Dim mDif As String, mdif1 As String, mdif2 As String
                 mDif = DateDiff("d", Format(Abc!DOJ, "DD/MM/YYYY"), Format(Abc!DOl, "DD/MM/YYYY"))
                 
                 If mDif >= 365 Then
                    mdif1 = Round(mDif / 365, 2)
                    If InStr("1", mdif1, ".") Then
                        mdif2 = Left(mdif1, InStr("1", mdif1, "."))
                        mdif2 = Replace(mdif1, mdif2, "")
                        mdif2 = Replace(mdif2, ".", "")
                        oSheet.Cells(19, 3) = mdif2
                    Else
                        oSheet.Cells(19, 3) = mDif
                    End If
                 Else
                    oSheet.Cells(19, 3) = mDif
                 End If
                 
                 oSheet.Cells(19, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(19, 4) = "Days X Year"
                 
                 If Val(mDif / 365) > 1 Then
                    mdif1 = Replace(Left(mdif1, InStr("1", mdif1, ".")), ".", "")
                    oSheet.Cells(19, 5) = mdif1
                 Else
                    oSheet.Cells(19, 5) = ""
                 End If
                 
                 oSheet.Cells(19, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(19, 6) = "="
                 oSheet.Cells(19, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(19, 8) = "Days"
                 oSheet.Cells(19, 10) = Round(Val(Val(mBasic) * 15 * Val(mdif1)) / 26, 0)
                 
                 oSheet.Cells(20, 1) = "4"
                 oSheet.Cells(20, 2) = "Factory Wages Basic (One Month Notice Pay)"
                 oSheet.Cells(21, 1) = "5"
                 oSheet.Cells(21, 2) = "Bonus"
                 oSheet.Cells(21, 3) = CStr(Right(Year(Abc!DOl), 2)) + "-" + CStr(Right(Year(Abc!DOl), 2) + 1)
                 
                 oSheet.Cells(22, 1) = "TOTAL                        A = "
                 oSheet.Cells(22, 1).Font.Size = 11
                 oSheet.Cells(22, 1).Font.Bold = True
                 oSheet.Cells(22, 1).HorizontalAlignment = xlCenter
                 
                 oSheet.Range("A22:I22").Select
                 Selection.Merge
                 oSheet.Range("B14:H14").Select
                 Selection.Merge
                 
                 oSheet.Cells(24, 1) = "DEBIT"
                 oSheet.Cells(24, 1).Font.Bold = True
                 
                 oSheet.Cells(25, 1) = "Sr No."
                 oSheet.Cells(25, 2) = "Description"
                 oSheet.Cells(25, 1).HorizontalAlignment = xlCenter
                 oSheet.Cells(25, 1).VerticalAlignment = xlCenter
                 oSheet.Cells(26, 1) = "1"
                 oSheet.Cells(26, 2) = "Factory Wages Basic (One Month Notice Pay)"
                 oSheet.Cells(27, 1) = "2"
                 oSheet.Cells(27, 2) = "Loan Amount"
                 oSheet.Cells(28, 1) = "3"
                                    
                 oSheet.Cells(26, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(26, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(26, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(26, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(26, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(26, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(26, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(26, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(26, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(26, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Cells(32, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(32, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(32, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(32, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(32, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(32, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(32, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(32, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(32, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(32, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Cells(27, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(27, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(27, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(27, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(27, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(27, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(27, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(27, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(27, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(27, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Cells(28, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(28, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(28, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(28, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(28, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(28, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(28, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(28, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(28, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(28, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Cells(29, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(29, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(29, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(29, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(29, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(29, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(29, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(29, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(29, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(29, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Cells(30, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(30, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(30, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(30, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(30, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(30, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(30, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(30, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(30, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(30, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Cells(24, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(24, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(24, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(24, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(24, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(24, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(24, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(24, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(24, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(24, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Cells(25, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(25, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(25, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(25, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(25, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(25, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(25, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(25, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(25, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(25, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Cells(32, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(32, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(32, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(32, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(32, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(32, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(32, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(32, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(32, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(32, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(31, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(31, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(31, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(31, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(31, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(31, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(31, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(31, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(31, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(31, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Cells(33, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(33, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(33, 3).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(33, 4).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(33, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(33, 6).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(33, 7).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(33, 8).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(33, 9).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(33, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 
                 oSheet.Cells(25, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(25, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(25, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(25, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
                 oSheet.Cells(25, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(25, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(25, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(25, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
                 
                 oSheet.Cells(26, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(26, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(26, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(26, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
                 oSheet.Cells(26, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(26, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(26, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(26, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
                 
                 oSheet.Cells(27, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(27, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(27, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(27, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
                 oSheet.Cells(27, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(27, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(27, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(27, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
                
                 oSheet.Cells(28, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(28, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(28, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(28, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
                
                 oSheet.Cells(28, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(28, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(28, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(28, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
                 
                 oSheet.Cells(29, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(29, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(29, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(29, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
                 oSheet.Cells(29, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(29, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(29, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(29, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
                 
                 oSheet.Cells(30, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(30, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(30, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(30, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
                 oSheet.Cells(30, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(30, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(30, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(30, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
                 
                 oSheet.Cells(31, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(31, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(31, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(31, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
                 oSheet.Cells(31, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(31, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(31, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(31, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
                
                 oSheet.Cells(30, 1) = "5"
                 oSheet.Cells(30, 2) = "Professional Tax"
                 
                 oSheet.Cells(31, 1) = "TOTAL                        B = "
                 oSheet.Cells(31, 1).Font.Size = 11
                 oSheet.Cells(31, 1).Font.Bold = True
                 oSheet.Cells(31, 1).HorizontalAlignment = xlCenter
                 oSheet.Range("A31:I31").Select
                 Selection.Merge
                 
                 oSheet.Cells(33, 1) = "Factory Wages Basic / Payable"
                 oSheet.Cells(33, 6) = "Final Amount = (A-B) "
                 oSheet.Cells(33, 1).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(33, 1).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(33, 1).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(33, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
                 oSheet.Range("A33:E33").Select
                 Selection.Merge
                 
                 oSheet.Range("F33:I33").Select
                 Selection.Merge
                 
                 oSheet.Cells(33, 5).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(33, 5).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(33, 5).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(33, 5).Borders(xlEdgeTop).LineStyle = xlContinuous
                 
                 oSheet.Cells(33, 10).Borders(xlEdgeBottom).LineStyle = xlContinuous
                 oSheet.Cells(33, 10).Borders(xlEdgeLeft).LineStyle = xlContinuous
                 oSheet.Cells(33, 10).Borders(xlEdgeRight).LineStyle = xlContinuous
                 oSheet.Cells(33, 10).Borders(xlEdgeTop).LineStyle = xlContinuous
                
                 oSheet.Cells(29, 1) = "4"
                 oSheet.Cells(29, 2) = "PF : 12% of PF Basic " + CStr(MonthName(Month(Abc!DOl)) + "-" + CStr(Year(Abc!DOl)))
                 
                 oSheet.Cells(34, 1) = "Above statement & amount is accepted to receiver "
                 
                 
                 
                 oSheet.Cells(38, 1) = "_______________"
                 oSheet.Cells(38, 3) = "            _______________"
                 oSheet.Cells(38, 5) = "              _______________"
                 oSheet.Cells(38, 7) = "_______________"
                 oSheet.Cells(38, 9) = "      _______________"
                 
                 oSheet.Cells(39, 1) = "   Prepared By"
                 oSheet.Cells(39, 3) = "                 Dy. Manager "
                 oSheet.Cells(39, 5) = "                  Sr. Manager"
                 oSheet.Cells(39, 7) = "        Director"
                 oSheet.Cells(39, 9) = "              Receiver "
                 
                 oSheet.Cells(40, 1) = "(Personal & Admin)"
                 oSheet.Cells(40, 3) = "        (Personal & Admin)"
                 oSheet.Cells(40, 5) = "                  Comm. R.O."
                 
                 
                 oSheet.Range("B25:I25").Select
                 Selection.Merge
                 
                 
                 With oSheet.Range("A1:J1")
                     .Borders(xlEdgeTop).LineStyle = xlContinuous
                 End With
                 With oSheet.Range("A46:J46")
                     .Borders(xlEdgeBottom).LineStyle = xlContinuous
                 End With
                 With oSheet.Range("A1:A46")
                     .Borders(xlEdgeLeft).LineStyle = xlContinuous
                 End With
                 With oSheet.Range("J1:J46")
                     .Borders(xlEdgeRight).LineStyle = xlContinuous
                 End With
                 oSheet.Cells(25, 10) = "Amount"
                 oSheet.Cells(25, 10).HorizontalAlignment = xlCenter
                 oSheet.Cells(25, 10).VerticalAlignment = xlCenter
                 oSheet.Cells(22, 10) = "=SUM(J17:J21)"
                 oSheet.Cells(31, 10) = "=SUM(J26:J30)"
                 oSheet.Cells(33, 10) = "=J22-J31"
    End If
    Abc.Close
    Unload Me
    
End Sub

Private Sub Form_Load()
    Dim mDataBase As String
    Dim mSqlServer As String, mPWD As String
    cnndatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    Dim rsmain As New ADODB.Recordset
    rsmain.CursorLocation = adUseClient
    rsmain.Open "Select * from sqlserver", cnndatabase, adOpenStatic, adLockPessimistic
    If rsmain.EOF = False Then
        'mDataBase = rsmain.Fields("databasename")
        mServer = rsmain.Fields("servername")
        mNature = rsmain.Fields("nature001")
        mnTfatSet = rsmain.Fields("ntfatset")
    End If
    rsmain.Close
    cnndatabase.Close
    
    cnndatabase.Open "Provider=SQLOLEDB.1;Uid=SA;Data Source=" & mServer & ";Initial Catalog=" & mNature & ""
    
    Dim mRs As New ADODB.Recordset
    mRs.Open "Select Code,Name From " + mnTfatSet + ".dbo.TfatComp", cnndatabase, adOpenDynamic, adLockReadOnly
    CmbComp.Clear
    Do While mRs.EOF <> True
        CmbComp.AddItem mRs!Code + "-" + mRs!Name
        mRs.MoveNext
    Loop
    mRs.Close
    CmbComp.Text = CmbComp.List(0)
    
    
End Sub
Public Function FindValue(ByVal xSqlstr As String)
    FindValue = ""
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open xSqlstr, cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.RecordCount > 0 Then FindValue = Rs.Fields(0)
    Rs.Close
End Function
