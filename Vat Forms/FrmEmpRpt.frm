VERSION 5.00
Object = "{E644C91B-78F7-4D86-8316-181A41A236A9}#1.0#0"; "XPButton.ocx"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Begin VB.Form FrmEmpRpt 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "T.Fat"
   ClientHeight    =   4185
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8955
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   9.75
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "FrmEmpRpt.frx":0000
   ScaleHeight     =   4185
   ScaleWidth      =   8955
   StartUpPosition =   2  'CenterScreen
   Begin ProjetXPButton.XPButton CmdGenerate 
      DragIcon        =   "FrmEmpRpt.frx":81CE2
      Height          =   495
      Left            =   6960
      TabIndex        =   2
      Top             =   3240
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   873
      Caption         =   "&Generate"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSForms.ComboBox CmbMachine 
      Height          =   300
      Left            =   6480
      TabIndex        =   1
      Top             =   1920
      Width           =   2175
      VariousPropertyBits=   746604571
      BackColor       =   16777215
      BorderStyle     =   1
      DisplayStyle    =   3
      Size            =   "3836;529"
      MatchEntry      =   1
      ShowDropButtonWhen=   2
      SpecialEffect   =   0
      FontName        =   "Arial"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Period"
      ForeColor       =   &H00404040&
      Height          =   240
      Left            =   4920
      TabIndex        =   7
      Top             =   1560
      Visible         =   0   'False
      Width           =   630
   End
   Begin MSForms.ComboBox CmbPeriod 
      Height          =   300
      Left            =   6480
      TabIndex        =   6
      Top             =   1560
      Visible         =   0   'False
      Width           =   2175
      VariousPropertyBits=   746604571
      BorderStyle     =   1
      DisplayStyle    =   3
      Size            =   "3836;529"
      MatchEntry      =   1
      ShowDropButtonWhen=   2
      SpecialEffect   =   0
      FontName        =   "Arial"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Company"
      ForeColor       =   &H00404040&
      Height          =   240
      Left            =   4920
      TabIndex        =   5
      Top             =   1320
      Width           =   900
   End
   Begin MSForms.ComboBox CmbComp 
      Height          =   300
      Left            =   6480
      TabIndex        =   4
      Top             =   1320
      Width           =   2175
      VariousPropertyBits=   746604571
      BackColor       =   16777215
      BorderStyle     =   1
      DisplayStyle    =   3
      Size            =   "3836;529"
      MatchEntry      =   1
      ShowDropButtonWhen=   2
      SpecialEffect   =   0
      FontName        =   "Arial"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Machine No."
      ForeColor       =   &H00404040&
      Height          =   240
      Left            =   4920
      TabIndex        =   3
      Top             =   1920
      Width           =   1185
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      X1              =   4440
      X2              =   4440
      Y1              =   120
      Y2              =   4080
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Employee Details Report"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   360
      Left            =   4920
      TabIndex        =   0
      Top             =   240
      Width           =   3705
   End
End
Attribute VB_Name = "FrmEmpRpt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mConnData As New ADODB.Connection, mConnTfat As New ADODB.Connection
Public mRs As New ADODB.Recordset
Public nRs As New ADODB.Recordset
Public mRs1 As New ADODB.Recordset
Public mRs2 As New ADODB.Recordset
Public mRs3 As New ADODB.Recordset
Public mtax As New ADODB.Recordset
Public mBookType As New ADODB.Recordset
Public DataBase As String
Public nTfat As String, Server As String
Public mCount As Integer
Public SelBook As String
Public SelTax As String

Private Sub Form_Load()
    nTfat = nTfat
    Server = "SERVER1"
    nTfat = "nKnack"
    mConnTfat.Open ("Provider=SQLOLEDB.1;Uid=SA;Data Source=" & Server & ";Initial Catalog=" & nTfat & "")
    mRs.Open "Select Code,Name From TfatComp", mConnTfat, adOpenDynamic, adLockReadOnly
    CmbComp.Clear
    Do While mRs.EOF <> True
        CmbComp.AddItem mRs!code + "-" + mRs!Name
        mRs.MoveNext
    Loop
    mRs.Close
    
    CmbComp.Text = CmbComp.List(0)
    DataBase = "Knack001"
    mConnData.Open ("Provider=SQLOLEDB.1;UID=SA;Data Source=" & Server & ";Initial Catalog=" & DataBase & " ")
    nRs.Open "select Dft from Addons Where Head='ATTEDANCE MACHINE NO' and Subtype='@E' order by Dft", mConnData, adOpenDynamic, adLockReadOnly
    CmbMachine.Clear
    Do While nRs.EOF <> True
        CmbMachine.AddItem nRs!Dft
        nRs.MoveNext
    Loop
    nRs.Close
    
   
End Sub

Public Function FindValue(ByVal xsqlstr As String)
    FindValue = ""
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open xsqlstr, mConnData, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.RecordCount > 0 Then FindValue = Rs.Fields(0)
    Rs.Close
End Function

Private Sub CmbComp_Change()
        'mRs.Open "Select Convert(Varchar,StartDate,105)+' - '+Convert(Varchar,LastDate ,105)+'-'+DatabaseName From TfatPerd Where Code='" & Mid(CmbComp.Text, 1, 3) & "' Order by PerdCode", mConnTfat, adOpenDynamic, adLockReadOnly
        mRs.Open "Select Convert(Varchar,StartDate,105)+' - '+Convert(Varchar,LastDate ,105) From TfatPerd Where Code='" & Mid(CmbComp.Text, 1, 3) & "' Order by PerdCode", mConnTfat, adOpenDynamic, adLockReadOnly
        CmbPeriod.Clear
        Do While mRs.EOF <> True
            CmbPeriod.AddItem mRs.Fields(0)
            mRs.MoveNext
        Loop
        mRs.Close
End Sub

Private Sub CmdGenerate_Click()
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
            oSheet.Rows.Cells(1, 1).Formula = "Active"
            oSheet.Rows.Cells(1, 2).Formula = "LeavingDate"
            oSheet.Rows.Cells(1, 3).Formula = "Cardno"
            oSheet.Rows.Cells(1, 4).Formula = "Paycode"
            oSheet.Rows.Cells(1, 5).Formula = "Emp_Name"
            oSheet.Rows.Cells(1, 6).Formula = "Gurdian_Name"
            oSheet.Rows.Cells(1, 7).Formula = "DOB"
            oSheet.Rows.Cells(1, 8).Formula = "DOJ"
            oSheet.Rows.Cells(1, 9).Formula = "Company_Code"
            oSheet.Rows.Cells(1, 10).Formula = "Department_Code"
            oSheet.Rows.Cells(1, 11).Formula = "Category_Code"
            oSheet.Rows.Cells(1, 12).Formula = "Section_Code"
            oSheet.Rows.Cells(1, 13).Formula = "Grade_Code"
            oSheet.Rows.Cells(1, 14).Formula = "HOD_Code"
            oSheet.Rows.Cells(1, 15).Formula = "Married"
            oSheet.Rows.Cells(1, 16).Formula = "Relationship"
            oSheet.Rows.Cells(1, 17).Formula = "Sex"
            oSheet.Rows.Cells(1, 18).Formula = "Blood_Group"
            oSheet.Rows.Cells(1, 19).Formula = "Qualification"
            oSheet.Rows.Cells(1, 20).Formula = "Exp."
            oSheet.Rows.Cells(1, 21).Formula = "Designation"
            oSheet.Rows.Cells(1, 22).Formula = "Bus_Route"
            oSheet.Rows.Cells(1, 23).Formula = "PF_Number"
            oSheet.Rows.Cells(1, 24).Formula = "ESI_Number"
            oSheet.Rows.Cells(1, 25).Formula = "Vehical_Number"
            oSheet.Rows.Cells(1, 26).Formula = "Permanent_Address"
            oSheet.Rows.Cells(1, 27).Formula = "Pincode_Permanent"
            oSheet.Rows.Cells(1, 28).Formula = "Contact_Number_Permanent"
            oSheet.Rows.Cells(1, 29).Formula = "Communication_Address"
            oSheet.Rows.Cells(1, 30).Formula = "Pincode_Communication"
            oSheet.Rows.Cells(1, 31).Formula = "Contact_Number_Communication"
            oSheet.Rows.Cells(1, 32).Formula = "Reason_For_Leaving"
            oSheet.Rows.Cells(1, 33).Formula = "EmailID"
            oSheet.Rows.Cells(1, 34).Formula = "IsRoundTheClock"
            oSheet.Rows.Cells(1, 35).Formula = "No_of_Punch"
            oSheet.Rows.Cells(1, 36).Formula = "OT_Allowed"
            oSheet.Rows.Cells(1, 37).Formula = "OS_Allowed"
            oSheet.Rows.Cells(1, 38).Formula = "SHIFT_TYPE"
            oSheet.Rows.Cells(1, 39).Formula = "Shift_Code"
            oSheet.Rows.Cells(1, 40).Formula = "SHIFT_PATTERN"
            oSheet.Rows.Cells(1, 41).Formula = "ISAUTOSHIFT"
            oSheet.Rows.Cells(1, 42).Formula = "AUTHORISED_SHIFTS"
            oSheet.Rows.Cells(1, 43).Formula = "SHIFT_REMAINING_DAYS"
            oSheet.Rows.Cells(1, 44).Formula = "SHIFT_CHANGE_AFTER_HOW_MANY_DAYS"
            oSheet.Rows.Cells(1, 45).Formula = "1st_Week_Off"
            oSheet.Rows.Cells(1, 46).Formula = "2nd_Week_Off"
            oSheet.Rows.Cells(1, 47).Formula = "Is_2nd_WeekOff_Fullday"
            oSheet.Rows.Cells(1, 48).Formula = "Shift_if_2nd_Weekoff_HalfDay"
            oSheet.Rows.Cells(1, 49).Formula = "2nd_WeekOff_Pattern"
            oSheet.Rows.Cells(1, 50).Formula = "PERMISSIBLE_LATE_ARRIVAL"
            oSheet.Rows.Cells(1, 51).Formula = "PERMISSIBLE_EARLY_DEPARTURE"
            oSheet.Rows.Cells(1, 52).Formula = "MAXIMUM_WORKING_HOURS_IN_A_DAY"
            oSheet.Rows.Cells(1, 53).Formula = "OUT_PASS_DURATION"
            oSheet.Rows.Cells(1, 54).Formula = "OUT_PASS_FREQUENCYE"
            oSheet.Rows.Cells(1, 55).Formula = "CONSIDER_TIME_LOSS"
            oSheet.Rows.Cells(1, 56).Formula = "HALF_DAY_MARKING"
            oSheet.Rows.Cells(1, 57).Formula = "SHORT_LEAVE_MARKING"
            oSheet.Rows.Cells(1, 58).Formula = "PRESENT_MARKING_DURATION"
            oSheet.Rows.Cells(1, 59).Formula = "MAXIMUM_ABSENT_HOUR_FOR_HALF_DAY"
            oSheet.Rows.Cells(1, 60).Formula = "MINIMUM_ABSENT_HOUR_FOR_HALF_DAY"
            oSheet.Rows.Cells(1, 61).Formula = "OVERTIME_RATE_PER_HOUR"
            oSheet.Rows.Cells(1, 62).Formula = "OVER_STAY_MINUS"
            oSheet.Rows.Cells(1, 63).Formula = "IS_HALF_LATE_EARLY"
            oSheet.Rows.Cells(1, 64).Formula = "HALF_LATE_ARRIVAL"
            oSheet.Rows.Cells(1, 65).Formula = "HALF_EARLY_DEPARTURE"
            
'            sqlstring = "select (case when E.Status='W' then 'Y' else 'N' End) as ACTIVE,E.Dol as LEAVINGDATE,E.EmpCompid as CARDNO,E.EmpCompId as PAYCODE,"
'            sqlstring = sqlstring + "E.ESname+' '+E.EName as EMP_NAME,Isnull((select top 1 FlyMemName from EMPFamily where EmpCode=E.EmpId and Relation like 'FA%' and branch=E.Branch),'')"
'            sqlstring = sqlstring + "as GUARDIAN_NAME,E.DOB as DOB,E.DOJ as DOJ,(case when isnull(F004,'') in ('A','B','C') then 'KP' else (Case when isnull(F004,'')='D' then 'KP1' else"
'            sqlstring = sqlstring + "(case when isnull(F004,'')='Q' then 'AQ' else '' end)end)end) as COMPANY_CODE,isnull(E.DeptNo,'') as DEPARTMENT_CODE,isnull(E.CateNo,'') as CATEGORY_CODE,"
'            sqlstring = sqlstring + "left(isnull(F002,''),3) as SECTION_CODE,(select top 1 Grade from Grade where GradeNo=E.GradeNo) as GRADE_CODE,'' as HOD_Code,"
'            sqlstring = sqlstring + "(case when E.Married=1 then 'Y' else 'N' end) as MARRIED,(select top 1 Relation from EMpFamily where EmpCode=E.EmpId and Relation Like 'FA%' and "
'            sqlstring = sqlstring + "branch=E.Branch) as RELATIONSHIP,E.Sex as Sex,E.BloodGroup as BLOOD_GROUP,isnull(A.F047,'') as QUALIFICATION,isnull(A.F048,'') as EXPERIENCE,"
'            sqlstring = sqlstring + "(select top 1 post from Post where PostNo=E.PostNo) as DESIGNATION,'' as BUS_ROUTE,E.PFNo as  PF_NUMBER,E.ESICNo as ESI_NUMBER,'' as VEHICLE_NUMBER,"
'            sqlstring = sqlstring + "E.NAdd1+'. '+E.NAdd2+'. '+E.NAdd3+'. City-'+E.NCity as PERMANENT_ADDRESS,E.NPin as PINCODE_PERMANENT,E.NTel1 as CONTACT_NUMBER_PERMANANT,"
'            sqlstring = sqlstring + "E.Add1+'. '+E.Add2+'. '+E.Add3+'. City-'+E.City as COMMUNICATION_ADDRESS,E.Pin as PINCODE_COMMUNICATION,E.Tel1 as CONTACT_NUMBER_COMMUNICATION,"
'            sqlstring = sqlstring + "E.LeftReason as REASON_FOR_LEAVING,E.Email as E_MAIL,isnull(Left(A.F030,1),'') as ISROUNDTHECLOCK,isnull(Left(A.F028,1),'') as No_of_Punch,"
'            sqlstring = sqlstring + "isnull(Left(A.F039,1),'') as OT_ALLOWED,isnull(Left(A.F041,1),'') as OS_ALLOWED,isnull(Left(A.F009,1),'') as SHIFT_TYPE,"
'            sqlstring = sqlstring + "isnull(Left(A.F010,1),'') as SHIFT_CODE,isnull(A.F011,'') as SHIFT_PATTERN,isnull(left(A.F012,1),'') as ISAUTOSHIFT,"
'            sqlstring = sqlstring + "isnull(A.F013,'') as AUTHORISED_SHIFT_FOR_RUN_AUTO_SHIFT,isnull(A.F022,'') as SHIFT_REMAINING_DAY,isnull(A.F023,'') as SHIFT_CHANGE_AFTER_HOW_MANY_DAY,"
'            sqlstring = sqlstring + "isnull(Left(A.F018,3),'') as ST_WEEK_OFF,isnull(left(A.F019,3),'') as ND_WEEK_OFF,'' as Is_2nd_WeekOff_Fullday,"
'            sqlstring = sqlstring + "isnull(A.F020,'') as SHIFT_IF_2ND_WEEKOFF_HALFDAY,isnull(A.F021,'') as ND_WEEKOFF_PATTERN,isnull(A.F043,'') as PERMISSIBLE_LATE_ARRIVAL,"
'            sqlstring = sqlstring + "isnull(A.F044,'') as PERMISSIBLE_EARLY_DEPATURE,isnull(A.F029,'') as MAXIMUM_WORKING_HOURS_IN_A_DAY,isnull(A.F045,'') as OUT_PASS_DURATION,"
'            sqlstring = sqlstring + "isnull(A.F046,'') as OUT_PASS_FREQUANCY,isnull(left(A.F031,1),'') as CONSIDER_TIME_LOSS,isnull(left(A.F032,1),'') as HALF_DAY_MARKING,"
'            sqlstring = sqlstring + "isnull(left(A.F033,1),'') as SHORT_LEAVE_MARKING,isnull(A.F034,'') as PRESENT_MARKING_DURATION,isnull(A.F035,'') as MAX_ABSANT_HOUR_FOR_HALF_DAY,"
'            sqlstring = sqlstring + "isnull(A.F036,'') as MIN_ABSANT_OUR_FOR_HALF_DAY,isnull(A.F040,'') as OVERTIME_RATE_PER_HOUR,isnull(left(A.F042,1),'') as OVER_STAY_MINUS,"
'            sqlstring = sqlstring + "'' as IS_HALF_DAY_EARLY,'' as HALF_LATE_ARRIVAL,'' as HALF_EARLY_DEPATURE  from Employee E  "
'            sqlstring = sqlstring + "left outer join AddonMas A on E.Empid=A.EmpId and Branch=E.Branch where E.EmpId<>'' And A.F004 = '" + CmbMachine.Text + "' order by E.EmpCompId"

            sqlstring = "select (case when E.Status='W' then 'Y' else 'N' End) as ACTIVE,E.Dol as LEAVINGDATE,E.EmpCompid as CARDNO,E.EmpCompId as PAYCODE,"
            sqlstring = sqlstring + "E.ESname+' '+E.EName as EMP_NAME,Isnull((select top 1 FlyMemName from EMPFamily where EmpCode=E.EmpId and Relation like 'FA%' and branch=E.Branch),'')"
            sqlstring = sqlstring + "as GUARDIAN_NAME,E.DOB as DOB,E.DOJ as DOJ,(case when isnull(F004,'') in ('A','B','C') then 'KP' else (Case when isnull(F004,'')='D' then 'KP1' else"
            sqlstring = sqlstring + "(case when isnull(F004,'')='Q' then 'AQ' else '' end)end)end) as COMPANY_CODE,isnull(E.DeptNo,'') as DEPARTMENT_CODE,isnull(E.CateNo,'') as CATEGORY_CODE,"
            sqlstring = sqlstring + "left(isnull(F002,''),3) as SECTION_CODE,(select top 1 Grade from Grade where GradeNo=E.GradeNo and branch=E.Branch) as GRADE_CODE,'' as HOD_Code,"
            sqlstring = sqlstring + "(case when E.Married=1 then 'Y' else 'N' end) as MARRIED,(select top 1 Relation from EMpFamily where EmpCode=E.EmpId and Relation Like 'FA%' and "
            sqlstring = sqlstring + "branch=E.Branch) as RELATIONSHIP,E.Sex as Sex,E.BloodGroup as BLOOD_GROUP,isnull(A.F047,'') as QUALIFICATION,isnull(A.F048,'') as EXPERIENCE,"
            sqlstring = sqlstring + "(select top 1 post from Post where PostNo=E.PostNo and branch=E.Branch) as DESIGNATION,'' as BUS_ROUTE,E.PFNo as  PF_NUMBER,E.ESICNo as ESI_NUMBER,'' as VEHICLE_NUMBER,"
            sqlstring = sqlstring + "E.NAdd1+'. '+E.NAdd2+'. '+E.NAdd3+'. City-'+E.NCity as PERMANENT_ADDRESS,E.NPin as PINCODE_PERMANENT,E.NTel1 as CONTACT_NUMBER_PERMANANT,"
            sqlstring = sqlstring + "E.Add1+'. '+E.Add2+'. '+E.Add3+'. City-'+E.City as COMMUNICATION_ADDRESS,E.Pin as PINCODE_COMMUNICATION,E.Tel1 as CONTACT_NUMBER_COMMUNICATION,"
            sqlstring = sqlstring + "E.LeftReason as REASON_FOR_LEAVING,E.Email as E_MAIL,isnull(Left(A.F030,1),'') as ISROUNDTHECLOCK,isnull(Left(A.F028,1),'') as No_of_Punch,"
            sqlstring = sqlstring + "isnull(Left(A.F039,1),'') as OT_ALLOWED,isnull(Left(A.F041,1),'') as OS_ALLOWED,isnull(Left(A.F009,1),'') as SHIFT_TYPE,"
            sqlstring = sqlstring + "isnull(Left(A.F010,1),'') as SHIFT_CODE,isnull(A.F011,'') as SHIFT_PATTERN,isnull(left(A.F012,1),'') as ISAUTOSHIFT,"
            sqlstring = sqlstring + "isnull(A.F013,'') as AUTHORISED_SHIFT_FOR_RUN_AUTO_SHIFT,isnull(A.F022,'') as SHIFT_REMAINING_DAY,isnull(A.F023,'') as SHIFT_CHANGE_AFTER_HOW_MANY_DAY,"
            sqlstring = sqlstring + "isnull(Left(A.F018,3),'') as ST_WEEK_OFF,isnull(left(A.F019,3),'') as ND_WEEK_OFF,'' as Is_2nd_WeekOff_Fullday,"
            sqlstring = sqlstring + "isnull(A.F020,'') as SHIFT_IF_2ND_WEEKOFF_HALFDAY,isnull(A.F021,'') as ND_WEEKOFF_PATTERN,isnull(A.F043,'') as PERMISSIBLE_LATE_ARRIVAL,"
            sqlstring = sqlstring + "isnull(A.F044,'') as PERMISSIBLE_EARLY_DEPATURE,isnull(A.F029,'') as MAXIMUM_WORKING_HOURS_IN_A_DAY,isnull(A.F045,'') as OUT_PASS_DURATION,"
            sqlstring = sqlstring + "isnull(A.F046,'') as OUT_PASS_FREQUANCY,isnull(left(A.F031,1),'') as CONSIDER_TIME_LOSS,isnull(left(A.F032,1),'') as HALF_DAY_MARKING,"
            sqlstring = sqlstring + "isnull(left(A.F033,1),'') as SHORT_LEAVE_MARKING,isnull(A.F034,'') as PRESENT_MARKING_DURATION,isnull(A.F035,'') as MAX_ABSANT_HOUR_FOR_HALF_DAY,"
            sqlstring = sqlstring + "isnull(A.F036,'') as MIN_ABSANT_OUR_FOR_HALF_DAY,isnull(A.F040,'') as OVERTIME_RATE_PER_HOUR,isnull(left(A.F042,1),'') as OVER_STAY_MINUS,"
            sqlstring = sqlstring + "'' as IS_HALF_DAY_EARLY,'' as HALF_LATE_ARRIVAL,'' as HALF_EARLY_DEPATURE  from Employee E  "
            sqlstring = sqlstring + "left outer join AddonMas A on E.Empid=A.EmpId and Branch=E.Branch where E.EmpId<>'' And A.F004 = '" + CmbMachine.Text + "' order by E.EmpCompId"

            Set mRs = Nothing
            mRs.Open sqlstring, mConnData, adOpenStatic, adLockReadOnly
            
            Dim Row As Integer, Col As Integer, z As Integer
            Dim mNetTotal As String, mtax As String, mAddTax As String, mTotal As String, mRows As String
            z = 0
            For Row = 0 To mRs.RecordCount - 1
                For Col = 0 To mRs.Fields.Count - 1
                    
                    If Col = 1 Or Col = 6 Or Col = 7 Then
                        If Col = 1 And mRs.Fields(0) = "Y" Then
                            oSheet.Rows.Cells(Row + 2, Col + 1).Formula = ""
                        Else
                            oSheet.Rows.Cells(Row + 2, Col + 1).Formula = Format(mRs.Fields(Col), "DD-MMM-yyyy")
                        End If
                    Else
                        oSheet.Rows.Cells(Row + 2, Col + 1).Formula = mRs.Fields(Col)
                    End If
                    
                Next
                mRs.MoveNext
                mRows = Row + 1
            Next
            
    OExcel.Visible = True
    Unload Me
End Sub

