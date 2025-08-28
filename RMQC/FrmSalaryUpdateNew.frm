VERSION 5.00
Begin VB.Form FrmSalaryUpdate 
   Appearance      =   0  'Flat
   BackColor       =   &H0085FAF1&
   Caption         =   "Salary Update"
   ClientHeight    =   2850
   ClientLeft      =   120
   ClientTop       =   480
   ClientWidth     =   3525
   ClipControls    =   0   'False
   BeginProperty Font 
      Name            =   "Trebuchet MS"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   2850
   ScaleWidth      =   3525
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton CmdGenerate 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Generate Salary"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   720
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1800
      Width           =   2055
   End
   Begin VB.ComboBox dbcMonth 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      ItemData        =   "FrmSalaryUpdateNew.frx":0000
      Left            =   1680
      List            =   "FrmSalaryUpdateNew.frx":0028
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   360
      Width           =   795
   End
   Begin VB.ComboBox dbcYr 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      ItemData        =   "FrmSalaryUpdateNew.frx":0068
      Left            =   1650
      List            =   "FrmSalaryUpdateNew.frx":00D8
      TabIndex        =   0
      Text            =   "Combo1"
      Top             =   960
      Width           =   1095
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Month"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Index           =   0
      Left            =   480
      TabIndex        =   3
      Top             =   360
      Width           =   585
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Year"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Index           =   31
      Left            =   465
      TabIndex        =   2
      Top             =   960
      Width           =   435
   End
End
Attribute VB_Name = "FrmSalaryUpdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public mDate As String, mEmpId As String
Private Sub CmdGenerate_Click()
    Dim mRs As New ADODB.Recordset, msql As String
    mDate = XStd.LastDayOfMonth(dbcMonth.ListIndex + 1, dbcYr.Text) & "/" & dbcMonth.ListIndex + 1 & "/" & dbcYr.Text
    mFilterSql = " Mondate='" & MMddYY(CDate(mDate)) & "' And SalType = 'S'"
    
    msql = "Select name from Sysobjects where name ='TempSal1'"
    mRs.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
    If mRs.EOF <> True Then
    If mRs.Fields(0) <> "" Then
        Xmain.gsDbDbf.Execute "Drop table TempSal1"
    End If
    End If
    mRs.Close
    
    msql = "Select name from Sysobjects where name ='TempSal'"
    mRs.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
    If mRs.EOF <> True Then
    If mRs.Fields(0) <> "" Then
        Xmain.gsDbDbf.Execute "Drop table TempSal"
    End If
    End If
    mRs.Close
    msql = "Select Employee.PfAppl,Employee.Profappl,Count(Case When H.Worked> 11 then H.Empid Else 0 End) as Pdays,Employee.Empcompid as Compid," _
            & " Employee.Deptno as Dept,Employee.Postno,Employee.CateNo,Employee.EMpType, " _
            & " Employee.GradeNo,H.EmpID as Empid,H.Shift as Shift," _
            & " Employee.RateHour*employee.HrsPerDay as Rate,employee.Basic,Employee.HrsPerDay," _
            & " Sum(H.Worked)+Sum(H.OT1) as TotHours,Sum(Case When H.Worked> 11 then H.Worked Else 0 End) as Worked,Sum(H.Ot1) as OT1 into tempSal" _
            & " From Hourlyatten H Inner Join Employee on H.EmpID = Employee.EmpID" _
            & " Where Mondate='" & MMddYY(CDate(mDate)) & "' And Employee.Status = 'W'" _
            & " Group By H.EmpID,H.Shift,Employee.Empcompid," _
            & " Employee.Deptno,Employee.Postno,Employee.CateNo,Employee.EMpType,Employee.GradeNo," _
            & " Employee.RateHour , Employee.Basic, Employee.HrsPerDay, Employee.PfAppl, Employee.ProfAppl"
    
    Xmain.gsDbDbf.Execute msql
    
    msql = "Select TempSal.Worked,Tempsal.Ot1,Tempsal.EmpId,Compid,Dept,Postno,Cateno,Emptype,Gradeno," _
           & " Shift,Basic as BasicRate,Rate,Hrsperday,Pdays, " _
           & " Tothours,Basic*pdays as Basic,Case When Pfappl = 0 then 0 else " _
           & " (Basic*pdays)*12/100 end as PF,0 as Ptax " _
           & " ,Pdays*3 as Food,Rate/HrsPerDay*TotHours+(3*pdays) as GrossSal, " _
           & " 0 as OtherAmt into tempSal1 from TempSal " _
           & " Left outer join EmpAllowDeduct on Tempsal.Empid = EmpAllowDeduct.EmpID" _
           & " And Fld='V002'"
  
    Xmain.gsDbDbf.Execute msql
    
    msql = "Select Worked,Ot1,EmpId,Dept,Postno,Cateno,Emptype,gradeno,Shift,BasicRate,Rate,Hrsperday,Pdays," _
           & "Tothours,Basic,PTax,PF,Food,GrossSal,Case When GrossSal-Basic<0 then 0 else " _
           & "GrossSal-Basic End as OtherAmt From tempSal1 "
  
    mRs.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Dim mAddnew As New ADODB.Recordset, mAddnew1 As New ADODB.Recordset
            If CheckNextMonth <> True Then
                mAddnew1.Open "Select Mondate From Monthly where Mondate='" & MMddYY(CDate(FrmSalaryUpdate.mDate)) & "' And EmpID='" & mEmpId & "' And SalType = 'S' And Branch='" & Xmain.gsCurBranch & "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
                If mAddnew1.EOF = True Then
                    If Val(mRs!totHours) <> 0 Then
                    OpenRsAdd mAddnew, "Monthly"
                    With mAddnew
                         .AddNew
                         NullValueCheck mAddnew
                            !Branch = Xmain.gsCurBranch
                            !EmpID = mRs!EmpID
                            !All1 = mRs!Basic
                            !AllAmt1 = mRs!Basic
                            !AssYear = dbcYr.Text
                            !mondate = MMddYY(CDate(mDate))
                            !Basic = mRs!Basic
                            !Dept = mRs!Dept
                            !Post = mRs!Postno
                            !Emptype = mRs!Emptype
                            !Grade = mRs!Gradeno
                            !All2 = mRs!OtherAmt
                            !AllAmt2 = mRs!OtherAmt
                            If InStr(1, mRs!OT1, ".") <> 0 Then
                                !OT1 = IIf(Left(Right(mRs!OT1, 2), 1) >= 5, Round(mRs!OT1, 0), Round(mRs!OT1, 2))
                            Else
                                !OT1 = mRs!OT1
                            End If
                            If InStr(1, mRs!Worked, ".") <> 0 Then
                                !RegHr = IIf(Left(Right(mRs!Worked, 2), 1) >= 5, Round(mRs!Worked, 0), Round(mRs!Worked, 2))
                            Else
                                !RegHr = mRs!Worked
                            End If
                            !PFAmtEmp = mRs!Pf
                            Dim saldate As String
                            saldate = DateAdd("d", 1, mDate)
                            !saldate = saldate
                            !PresentDay = mRs!Pdays
                            !TotalAllow = mRs!Grosssal
                            !Totalded = mRs!Pf + mRs!Ptax + mRs!Food
                            !NetSalary = !TotalAllow - !Totalded
                            Dim mRecordSet As New ADODB.Recordset, mPTax As Double
                            mRecordSet.Open "Select * from PfMaster Where BRanch = '" + Xmain.gsCurBranch + "'", Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
                            If mRecordSet.EOF <> True Then
                                Do While mRecordSet.EOF <> True
                                    If !TotalAllow <= mRecordSet.Fields("HighPf") And !TotalAllow >= mRecordSet.Fields("LowPf") Then
                                        mPTax = mRecordSet.Fields("ProfAmt")
                                    End If
                                    mRecordSet.MoveNext
                                Loop
                            End If
                            mRecordSet.Close
                            If FindValue("Select Isnull(ProfAppl,0) From Employee Where Empid = " & mRs!EmpID & " And Branch = '" + Xmain.gsCurBranch + "'") = "1" Then
                                !Proftax = Val(mPTax)
                            End If
                            !SalType = "S"
                            !Ded2 = mRs!Food
                            !DedAmt2 = mRs!Food
                            !Category = mRs!cateno
                         .Update
                         .Close
                    End With
                    
                    OpenRsAdd mAddnew, "Monthly_Hourly"
                    With mAddnew
                         .AddNew
                         NullValueCheck mAddnew
                            !Branch = Xmain.gsCurBranch
                            !EmpID = mRs!EmpID
                            !mondate = MMddYY(CDate(mDate))
                            '!Regular = mRs!Worked
                            !RegularRt = mRs!BasicRate
                            '!OT1 = mRs!OT1
                            If InStr(1, mRs!OT1, ".") <> 0 Then
                                !OT1 = IIf(Left(Right(mRs!OT1, 2), 1) >= 5, Round(mRs!OT1, 0), Round(mRs!OT1, 2))
                            Else
                                !OT1 = mRs!OT1
                            End If
                            If InStr(1, mRs!Worked, ".") <> 0 Then
                                !Regular = IIf(Left(Right(mRs!Worked, 2), 1) >= 5, Round(mRs!Worked, 0), Round(mRs!Worked, 2))
                            Else
                                !Regular = mRs!Worked
                            End If
                            !Ot1rt = mRs!BasicRate
                            !SalType = "S"
                            !Lastupdatedate = Format(Now, "dd-mmm-yyyy")
                         .Update
                         .Close
                    End With
                 End If
                 mAddnew1.Close
                 End If
             End If
                mRs.MoveNext
        Loop
        MsgBox "Successfully Updated", vbOKOnly + vbInformation
    End If
    mRs.Close
    Unload Me
End Sub

Private Sub Form_Load()
dbcMonth.ListIndex = Month(Date) - 1
dbcYr.Text = Year(Date)
End Sub
Public Function NullValueCheck(xdatabase As ADODB.Recordset)
    Dim i As Integer
    For i = 0 To xdatabase.Fields.Count - 1
        'Debug.Print CStr(xdatabase.Fields(i).Type) + "  " + xdatabase.Fields(i).Name
        If (xdatabase.Fields(i).Value = Empty Or IsNull(xdatabase.Fields(i).Value) = True) And InStr(UCase(xdatabase.Fields(i).Name), "KEY") = 0 Then
            If xdatabase.Fields(i).Type = 200 Then  'varchar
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
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL" Then xdatabase.Fields(i).Value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL2" Then xdatabase.Fields(i).Value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "AUTHIDS" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "AUTHORISE" Then xdatabase.Fields(i).Value = "A00"
        If UCase(xdatabase.Fields(i).Name) = "ENTEREDBY" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "BRANCH" Then xdatabase.Fields(i).Value = gBranch
        If UCase(xdatabase.Fields(i).Name) = "TOUCHVALUE" Then xdatabase.Fields(i).Value = TouchValueGet
    Next
End Function


Public Function OpenRsAdd(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), Xmain.gsDbDbf, adOpenKeyset, adLockPessimistic, adCmdText
End Function

Private Function CheckNextMonth() As Boolean
    Dim rstmp As New ADODB.Recordset
    rstmp.CursorLocation = adUseClient
    CheckNextMonth = False
    With rstmp
        .Open "Select Mondate From Monthly where Mondate>'" & MMddYY(CDate(FrmSalaryUpdate.mDate)) & "' And EmpID='" & mEmpId & "' And SalType = 'S' And Branch='" & Xmain.gsCurBranch & "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
        If .RecordCount <> 0 Then
            XStd.nMsgBox "Next Month's Slip Is Already Prepared, So You Can't Delete It", vbCritical + vbOKOnly
            CheckNextMonth = True
            .Close
            Set rstmp = Nothing
            Exit Function
        End If
        .Close
        Set rstmp = Nothing
    End With
End Function
Public Function MMddYY(mDate As String) As String
    MMddYY = Format(mDate, "dd-mmm-yyyy")
End Function


Public Function FindValue(ByVal xSqlstr As String)
    FindValue = ""
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open xSqlstr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.RecordCount > 0 Then FindValue = Rs.Fields(0)
    Rs.Close
End Function


