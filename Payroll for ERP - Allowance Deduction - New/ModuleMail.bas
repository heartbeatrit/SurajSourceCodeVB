Attribute VB_Name = "ModuleMail"
Option Explicit
    Public cnnDataBase As New ADODB.Connection, gBranch As String, cnnAccess As New ADODB.Connection, gYearStDate As String, gYearEDDate As String
    Public gUser As String, gHWSerial As String, gType As String, gNature001 As String, gnTfatset As String, gYearCode As String, gSqlPwd As String
    Public xLib As New TfatStdLib
    Public gnTfatsetstr As String
    Public gDataBaseGenStr As String
Public Sub Main()
    Dim mCmd As String
    Dim rsMain As New ADODB.Recordset, mdatabase As String, mSqlServer As String
    mCmd = Command()
    If mCmd <> "" Then
        Dim mArr() As String
        mArr = Split(mCmd, "^")
        'mArr(0)=SQL Server Name
        'mArr(1)=nTfatset file Name
        'mArr(2)=Nature001 Name
        'mArr(3)=SQL Password
        'mArr(4)=
        'mArr(5)=Company Code
        'mArr(6)=Branch
        'mArr(7)=Product Serial No.
        'mArr(8)=User ID
        'mArr(9)=Tr. Type
        'mArr(10) = YearCode
        'mArr(11)=Year Start Date
        'mArr(12)=Year End Date
        mSqlServer = mArr(0)
        gnTfatset = mArr(1)
        gNature001 = mArr(2)
        gBranch = mArr(6)
        gHWSerial = Right(mArr(7), 5)
        gUser = mArr(8)
        gType = mArr(9)
        gYearCode = mArr(10)
        gYearStDate = mArr(11)
        gYearEDDate = mArr(12)
        gnTfatset = gnTfatset + ".dbo."
    End If
    
    cnnDataBase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    rsMain.CursorLocation = adUseClient
    rsMain.Open "select * from sqlserver", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
    If rsMain.EOF = False Then
        mdatabase = rsMain!Nature001
        mSqlServer = rsMain!ServerName
        gBranch = rsMain!Branch
        gHWSerial = rsMain!HWSerial
        'gSqlPwd = rsMain!Password
        gnTfatsetstr = rsMain!ntfatset + ".dbo."
        gDataBaseGenStr = gnTfatsetstr
    End If
    rsMain.Close
    cnnDataBase.Close
    
    Set cnnDataBase = Nothing
    
    cnnDataBase.ConnectionString = "Provider=SQLOLEDB.1;User Id=sa;PassWord=;server=" + mSqlServer + ";Initial Catalog=" + mdatabase
    cnnDataBase.Open
    
    'Gatepass inward
    'Exe Name : GetPassInward.exe
    'FrmGatePassInward.Show
    
    'HR Detail Update   Exe Name : PickDataFromBiomatrix.Exe
    'FrmPickTime.Show
    
    'Allowance and deduction setup
    'Exe Name : EmployeeWiseAllowanceDeduction.Exe
    'FrmAllowDeduct.Show
    
    'QC
    'Exe Name : QC.Exe
    'gUser = "Super"
    'FrmQC.Show
    FrmPassWord.Show
    'FrmAuthorisation.Show
    'Payroll    ' Getway to open diffrent payroll related exe.
    'Exe Name : Payroll.Exe
    'FrmPayroll.Show
    'Employee Wise Leave Gatepass Entry
    'Exe Name : PayrollGatePass.Exe
    'FrmGatePass.Show
merror:
    If Err.Number <> 0 Then MsgBox Err.Description
End Sub
    
Public Function GetSnoIncrease(mSno As String, mlength As Integer, Optional mTable As String = "", Optional mField As String = "", Optional mCond As String = "", Optional mSkipLengthFill As Boolean = False)
    If mTable = "" Then
        mSno = CStr(Val(mSno) + 1)
    Else
        mSno = CStr(Val(FindData(mTable, "IsNull(Max(Cast(" + mField + " as int)),0)", mCond)) + 1)
    End If
    If Len(mSno) < mlength And mSkipLengthFill = False Then
        mSno = Replace(Space(mlength - Len(mSno)), " ", "0") + mSno
    End If
    GetSnoIncrease = mSno
End Function

Public Function FindData(mTable As String, mField As String, Optional mCond As String = "", Optional mDataType As String = "T", Optional mSqlStr As String = "", Optional mTSGeneral As Boolean = False)
    On Error GoTo merror
    If mDataType = "N" Then
        mField = "IsNull(" + mField + ",0)"
    Else
        mField = "IsNull(" + mField + ",'')"
    End If
    
    If mTSGeneral = True Then mTable = "TSGeneral.Dbo." + mTable
    
    Dim rsFind As New ADODB.Recordset
    rsFind.CursorLocation = adUseClient
    rsFind.Open IIf(mSqlStr <> "", mSqlStr, "Select " + mField + " From " + mTable + IIf(mCond <> "", " Where " + mCond, "")), cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
    If rsFind.RecordCount > 0 Then
        FindData = rsFind.Fields(0)
    End If
    rsFind.Close
merror:
    If Err.Number <> 0 Then MsgBox Err.Description
End Function

Public Function FindValue(ByVal mSqlStr As String)
    Dim rs As New ADODB.Recordset
    FindValue = ""
    rs.CursorLocation = adUseClient
    rs.Open mSqlStr, cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
    If rs.EOF = False Then
        FindValue = rs.Fields(0)
    End If
    rs.Close
End Function

Public Function PAD(mStr As String, mlength As Integer, Optional mReplaceWith As String = "0", Optional mRight As Boolean = True) As String
    PAD = mStr
    If Len(Trim(mStr)) < mlength Then
        If mRight = True Then
            PAD = Replace(Space(mlength - Len(Trim(mStr))) + mStr, " ", mReplaceWith)
        Else
            PAD = Replace(mStr + Space(mlength - Len(Trim(mStr))), " ", mReplaceWith)
        End If
    End If
End Function
Public Function comboboxaddfromdata(cmbData As ComboBox, mSqlStr As String, fldname As String)
    cmbData.Clear
    Dim rsCnn As New ADODB.Recordset
    rsCnn.CursorLocation = adUseClient
    rsCnn.Open mSqlStr, cnnDataBase, adOpenKeyset, adLockReadOnly
    If rsCnn.EOF = False Then
        rsCnn.MoveFirst
        If fldname <> "" Then
            Do Until rsCnn.EOF
                cmbData.AddItem rsCnn.Fields(fldname)
                rsCnn.MoveNext
            Loop
        Else
            Do Until rsCnn.EOF
                cmbData.AddItem rsCnn.Fields(0)
                rsCnn.MoveNext
            Loop
        End If
    End If
    rsCnn.Close
End Function

Public Function MMddYY(mDate As String)
    MMddYY = Format(mDate, "dd-mmm-yyyy")
End Function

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
        
        'If UCase(xdatabase.Fields(i).Name) = "HWSERIAL" Then xdatabase.Fields(i).Value = gHWSerial
        'If UCase(xdatabase.Fields(i).Name) = "HWSERIAL2" Then xdatabase.Fields(i).Value = gHWSerial
        'If UCase(xdatabase.Fields(i).Name) = "AUTHIDS" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "AUTHORISE" Then xdatabase.Fields(i).Value = "A00"
        'If UCase(xdatabase.Fields(i).Name) = "ENTEREDBY" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "BRANCH" Then xdatabase.Fields(i).Value = gBranch
        If UCase(xdatabase.Fields(i).Name) = "TOUCHVALUE" Then xdatabase.Fields(i).Value = Format(FindValue("Select getdate()"), "yyyymmddhhmm")
    Next
End Function

Public Function ComboAdd(cmbData As ComboBox, mSqlStr As String, Optional mItemDataField As String = "")
    cmbData.Clear
    Dim rsCnn As New ADODB.Recordset, i As Integer
    rsCnn.CursorLocation = adUseClient
    rsCnn.Open mSqlStr, cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
    If rsCnn.RecordCount > 0 Then
        i = 0
        rsCnn.MoveFirst
        Do Until rsCnn.EOF
            cmbData.AddItem rsCnn.Fields(0), i
            If mItemDataField <> "" Then
                cmbData.ItemData(i) = Val(rsCnn.Fields(mItemDataField))
            End If
            i = i + 1
            rsCnn.MoveNext
        Loop
    End If
    rsCnn.Close
End Function

Public Function ReadFile(ByVal xFile As String) As String
    If Dir(xFile) = "" Then Exit Function
    ReadFile = ""
    Dim MyChar
    MyChar = ""
    'On Error GoTo mfilenotfound
    Open xFile For Input As #1  ' Open file.
    Do While Not EOF(1)   ' Loop until end of file.
       MyChar = Input(1, #1)   ' Get one character.
       ReadFile = ReadFile + MyChar
    Loop
    Close #1   ' Close file.
End Function

Public Function OpenRsAdd(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), cnnDataBase, adOpenKeyset, adLockPessimistic, adCmdText
End Function

Public Function OpenRsView(ByVal xDb As ADODB.Recordset, Optional ByVal mdatabase As String = "", Optional ByVal mCond As String = "", Optional ByVal mField As String = "", Optional ByVal mSqlStr As String = "", Optional ByVal mOrder As String = "", Optional ByVal mGroup As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(Trim(mSqlStr) <> "", mSqlStr, "Select " + IIf(Trim(mField) <> "", mField, "*") + " From " + mdatabase + IIf(mCond <> "", " Where " + mCond, " ") + IIf(mGroup <> "", " Group By " + mGroup, " ") + IIf(mOrder <> "", " Order By " + mOrder, " ")), cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
End Function

Public Function DropTable(xTable As String)
    On Error Resume Next
    cnnDataBase.Execute "drop table " + xTable
End Function

Public Function NumericText(keyvalue As Integer, keystring As TextBox, Optional mNegAccept As Boolean = False, Optional mDecimal As Boolean = True)
    If keyvalue = 8 Then
        If keystring.Text <> "" Then
          If Len(keystring.Text) <= 1 Then
             keystring.Text = ""
          Else
             keystring.Text = Mid(keystring, 1, Len(keystring.Text) - 1)
             keystring.SelStart = Len(keystring.Text) + 1
          End If
       End If
    End If
    If keyvalue >= 48 And keyvalue <= 57 Then
       keyvalue = keyvalue
    Else
       If keyvalue = 46 Then
          keyvalue = keyvalue
       ElseIf keyvalue = 189 Then
          keyvalue = keyvalue
       ElseIf keyvalue = 45 Then
          keyvalue = keyvalue
       Else
          keyvalue = 0
       End If
    End If
    If InStr(keystring.Text, "-") > 1 Then keystring.Text = ""
End Function

Public Function TextBoxBlank(mForm As Form, Optional mTag As String = "")
    Dim NewControl As Variant
    For Each NewControl In mForm.Controls
        If TypeOf NewControl Is TextBox Then
            If NewControl.Tag = mTag Then
                NewControl.Text = ""
            End If
        End If
    Next
End Function

Public Function CheckBoxBlank(mForm As Form, Optional mTag As String = "")
    Dim NewControl As Variant
    For Each NewControl In mForm.Controls
        If TypeOf NewControl Is CheckBox Then
            If NewControl.Tag = mTag Then
                NewControl.Value = 0
            End If
        End If
    Next
End Function

Public Function TextBoxEnable(mForm As Form, mEnable As Boolean, Optional mEffectCombo As Boolean = False, Optional mEffectListBox As Boolean = False, Optional mTag As String = "", Optional mEffectCheckBox As Boolean = False)
    Dim NewControl As Variant
    For Each NewControl In mForm.Controls
        If TypeOf NewControl Is TextBox Then
            If NewControl.Tag = mTag Then NewControl.Enabled = mEnable
        End If
        If TypeOf NewControl Is ComboBox And mEffectCombo = True Then
            NewControl.Enabled = mEnable
        End If
        If TypeOf NewControl Is ListBox And mEffectListBox = True Then
            NewControl.Enabled = mEnable
        End If
        If TypeOf NewControl Is CheckBox Then
            NewControl.Enabled = mEnable
        End If
    Next
End Function

Public Function TouchValueGet() As Currency
    Dim mStr As String
    TouchValueGet = Val(Format(Date + Time, "YYYYMMDDHHMM"))
End Function

Public Function FindFieldInTable(mField As String, mTable As String) As Boolean
    FindFieldInTable = False
    Dim i As Integer, rsData As New ADODB.Recordset
    OpenRsView rsData, mTable
    For i = 0 To rsData.Fields.Count - 1
        If UCase(rsData.Fields(i).Name) = UCase(mField) Then
            FindFieldInTable = True
            Exit For
        End If
    Next
End Function


Public Function FormSetup(mForm As Form, Optional mNotChangeForm As Boolean = True, Optional mWidthChange As Boolean = True, Optional mChangeHeightWidth As Boolean = False)
    Dim mHeight As Integer, mWidth As Integer, mFrame As Boolean
    'mHeight = FrmMain.StatusBar.Top - FrmStartUp.Height
    'mWidth = FrmMain.Width
        
    Dim mDiff As Integer
    
    If mNotChangeForm <> False Then
        With mForm
            If .Height < mHeight Then
                .Height = mHeight - 100
                'If mWidthChange = True Then .Width = mWidth - 750
                Dim NewControl As Variant
                
                For Each NewControl In mForm.Controls
                    If TypeOf NewControl Is Frame Then
                        If UCase(NewControl.Name) = "FRAMEFOOTER" Then
                            NewControl.Top = .Height - NewControl.Height - 200
                            mFrame = True
                        End If
                    End If
                Next
                
                For Each NewControl In mForm.Controls
                    If TypeOf NewControl Is MSHFlexGrid Then
                        If UCase(NewControl.Name) = "GRID" Then
                            If mFrame = True Then
                                NewControl.Height = .FrameFooter.Top - .Grid.Top - 200
                            End If
                        End If
                    End If
                Next
            End If
        End With
    End If
    
    'mForm.Top = FrmStartUp.Height + ((mHeight - mForm.Height) / 2)
    mForm.Left = ((mWidth - mForm.Width) / 2)
End Function

'Public Function FetchNumPad(Optional mDecimalNotRequire As Boolean = False, Optional mPwd As Boolean = False, Optional mHeading As String = "") As Currency
'    FetchNumPad = 0
'    With FrmNumPad
'        .lblFormheading.Caption = mHeading
'        .mPwd = mPwd
'        If mDecimalNotRequire = True Then
'            .Tag = "N"
'        Else
'            .Tag = ""
'        End If
'        .Show vbModal
'        FetchNumPad = Val(.Tag)
'    End With
'    Unload FrmNumPad
'End Function

'Public Function FetchKeyboard() As String
'    FetchKeyboard = ""
'    With FrmKeyBoard
'        .Tag = ""
'        .Show vbModal
'        If .Tag <> "" Then FetchKeyboard = .Tag
'    End With
'    Unload FrmKeyBoard
'End Function
