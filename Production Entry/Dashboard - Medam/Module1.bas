Attribute VB_Name = "Module1"
    Option Explicit
    Public gUser As String
    Public gBranch As String
    Public gHWSerial As String
    Public gHWSerial2 As String
    Public gYearcode As String
    Public gNature001 As String
    Public gnTfatSet As String
    
    Public gMaintype As String
    Public gSubtype As String
    Public gType As String
    Public gCompcode As String
    Public gPerd As String
    Public gEntrymode As String
    Public gPrefix As String
    Public gSrl As String
    
    Public mDataBase As String
    'Global variable from controlpara
    Public gsExciseDec As Integer
    Public mFilesno As Integer
    Public gCompany As String
    Public CnnDatabase As New ADODB.Connection
    Public YearStDate As String
    Public YearEdDate As String
    Public gNonTransApplication As Boolean
    Public gSal As String
    Public gKnack As Boolean
    Public gDataBaseGenStr As String
    Private Declare Function GetProp Lib "user32.dll" Alias "GetPropA" ( _
                ByVal hwnd As Long, _
                ByVal lpString As String) As Long

Private Declare Function SetProp Lib "user32.dll" Alias "SetPropA" ( _
                ByVal hwnd As Long, _
                ByVal lpString As String, _
                ByVal hData As Long) As Long

Private Declare Function RemoveProp Lib "user32.dll" Alias "RemovePropA" ( _
                ByVal hwnd As Long, _
                ByVal lpString As String) As Long

Private Declare Function CallWindowProc Lib "user32.dll" Alias "CallWindowProcA" ( _
                ByVal lpPrevWndFunc As Long, _
                ByVal hwnd As Long, _
                ByVal Msg As Long, _
                ByVal wParam As Long, _
                ByVal lParam As Long) As Long

Private Declare Function SetWindowLong Lib "user32.dll" Alias "SetWindowLongA" ( _
                ByVal hwnd As Long, _
                ByVal nIndex As Long, _
                ByVal dwNewLong As Long) As Long

Private Declare Function GetWindowRect Lib "user32" ( _
                ByVal hwnd As Long, _
                lpRect As RECT) As Long
                
Private Declare Function GetParent Lib "user32" ( _
                ByVal hwnd As Long) As Long

Public Declare Function SendMessage Lib "user32.dll" Alias "SendMessageA" ( _
                ByVal hwnd As Long, _
                ByVal Msg As Long, _
                wParam As Any, _
                lParam As Any) As Long

Private Const GWL_WNDPROC = -4
Private Const WM_MOUSEWHEEL = &H20A
Private Const CB_GETDROPPEDSTATE = &H157

Private Type RECT
  Left As Long
  Top As Long
  Right As Long
  Bottom As Long
End Type

Private Function WindowProc(ByVal Lwnd As Long, ByVal Lmsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
  Dim MouseKeys As Long
  Dim Rotation As Long
  Dim Xpos As Long
  Dim Ypos As Long
  Dim fFrm As Form

  Select Case Lmsg
  
    Case WM_MOUSEWHEEL
    
      MouseKeys = wParam And 65535
      Rotation = wParam / 65536
      Xpos = lParam And 65535
      Ypos = lParam / 65536
      
      Set fFrm = GetForm(Lwnd)
      If fFrm Is Nothing Then
        ' it's not a form
        If Not IsOver(Lwnd, Xpos, Ypos) And IsOver(GetParent(Lwnd), Xpos, Ypos) Then
          ' it's not over the control and is over the form,
          ' so fire mousewheel on form (if it's not a dropped down combo)
          If SendMessage(Lwnd, CB_GETDROPPEDSTATE, 0&, 0&) <> 1 Then
            GetForm(GetParent(Lwnd)).MouseWheel MouseKeys, Rotation, Xpos, Ypos
            Exit Function ' Discard scroll message to control
          End If
        End If
      Else
        ' it's a form so fire mousewheel
        If IsOver(fFrm.hwnd, Xpos, Ypos) Then fFrm.MouseWheel MouseKeys, Rotation, Xpos, Ypos
      End If
  End Select
  
  WindowProc = CallWindowProc(GetProp(Lwnd, "PrevWndProc"), Lwnd, Lmsg, wParam, lParam)
End Function

Public Sub WheelHook(ByVal hwnd As Long)
  On Error Resume Next
  SetProp hwnd, "PrevWndProc", SetWindowLong(hwnd, GWL_WNDPROC, AddressOf WindowProc)
End Sub

Public Sub WheelUnHook(ByVal hwnd As Long)
  On Error Resume Next
  SetWindowLong hwnd, GWL_WNDPROC, GetProp(hwnd, "PrevWndProc")
  RemoveProp hwnd, "PrevWndProc"
End Sub

Public Sub FlexGridScroll(ByRef FG As MSHFlexGrid, ByVal MouseKeys As Long, ByVal Rotation As Long, ByVal Xpos As Long, ByVal Ypos As Long)
  Dim NewValue As Long
  Dim Lstep As Single

  On Error Resume Next
  With FG
    Lstep = .Height / .RowHeight(0)
    Lstep = Int(Lstep)
    If .Rows < Lstep Then Exit Sub
    Do While Not (.RowIsVisible(.TopRow + Lstep))
      Lstep = Lstep - 1
    Loop
    If Rotation > 0 Then
        NewValue = .TopRow - Lstep
        If NewValue < 1 Then
            NewValue = 1
        End If
    Else
        NewValue = .TopRow + Lstep
        If NewValue > .Rows - 1 Then
            NewValue = .Rows - 1
        End If
    End If
    .TopRow = NewValue
  End With
End Sub

Public Function IsOver(ByVal hwnd As Long, ByVal lX As Long, ByVal lY As Long) As Boolean
  Dim rectCtl As RECT
  GetWindowRect hwnd, rectCtl
  With rectCtl
    If lX >= .Left And lX <= .Right And lY >= .Top And lY <= .Bottom Then IsOver = True
  End With
End Function

Private Function GetForm(ByVal hwnd As Long) As Form
  For Each GetForm In Forms
    If GetForm.hwnd = hwnd Then Exit Function
  Next GetForm
  Set GetForm = Nothing
End Function


Sub Main()
    If App.PrevInstance = True Then
        MsgBox "This application is already running", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    Dim mCmd As String
    Dim mCmd1 As String
    Dim mpos As Integer
    mCmd = Command()
    'MsgBox mCmd
    '00101042008HEADOF     Super00108040903HEADOFAIVMPMCP
    '           13,10   UserId
    '00101042008HO         Super00108040903HO    EIVMPMWA        000008
    '1,11   YearCode
    '12,2   Branch
    '14,10  UserId
    '24,3   CompCode
    '27,8   Period
    '35,6   Branch
    '41,1   EntryMode
    '42,2   MainType
    '44,2   SubType
    '46,3   Type
    '49,8   Prefix
    '57,6   Srl
    'Change On 06-03-2009
    'gYearcode = Mid(mCmd, 1, 11)
    'gBranch = Trim(Mid(mCmd, 35, 6))
    'gUser = Trim(Mid(mCmd, 14, 10))
    'gCompcode = Mid(mCmd, 24, 3)
    'gPerd = Mid(mCmd, 27, 8)
    'gType = Mid(mCmd, 46, 3)
    'gMaintype = Mid(mCmd, 42, 2)
    'gSubtype = Mid(mCmd, 44, 2)
    'gEntrymode = Mid(mCmd, 41, 1)
    'gPrefix = Mid(mCmd, 49, 8)
    'gSrl = Mid(mCmd, 57, 6)
    
    'mCmd = "'00108040903HO    EIVMPMWA        000008ssssssssssssss"
    
    'MsgBox "" + mCmd + ""
    
    gNonTransApplication = False
    If Len(mCmd) <= 40 Then
        gBranch = Trim(Mid(Command(), 12, 2))
        gUser = Trim(Mid(Command(), 14, 10))
        gYearcode = Mid(Command(), 1, 11)
        gNonTransApplication = True
    Else
        gYearcode = Mid(mCmd, 1, 11)
        mCmd1 = Mid(mCmd, 12, Len(mCmd))
        mpos = InStr(1, mCmd1, Mid(mCmd, 1, 3))
        gUser = Trim(Mid(mCmd1, mpos - 10, 10))
        mCmd1 = Mid(mCmd1, InStr(1, mCmd1, Mid(mCmd, 1, 3)), Len(mCmd1))
        gCompcode = Mid(mCmd1, 1, 3)
        gPerd = Mid(mCmd1, 4, 8)
        gBranch = Trim(Mid(mCmd1, 12, 6))
        gEntrymode = Mid(mCmd1, 18, 1)
        gMaintype = Mid(mCmd1, 19, 2)
        gSubtype = Mid(mCmd1, 21, 2)
        gType = Mid(mCmd1, 23, 3)
        gPrefix = Mid(mCmd1, 26, 8)
        gSrl = Mid(mCmd1, 34, 6)
        'gSrl = Mid(mCmd1, 34, 8)
    End If
    
    If gEntrymode = "A" Then
       gEntrymode = "Add"
    ElseIf gEntrymode = "E" Then
       gEntrymode = "Edit"
    ElseIf gEntrymode = "D" Then
       gEntrymode = "Delete"
    ElseIf gEntrymode = "P" Then
       gEntrymode = "Print"
    End If
    
    Dim msqlserver As String, mPwd As String
    CnnDatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb"
    Dim rsmain As New ADODB.Recordset
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", CnnDatabase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        mDataBase = rsmain.Fields("databasename")
        msqlserver = rsmain.Fields("servername")
        'msoftware = rsmain.Fields("software")
        'gBranch = rsmain.Fields("branch")
        gHWSerial = rsmain.Fields("hwserial")
        gHWSerial2 = rsmain.Fields("hwserial2")
        YearStDate = rsmain.Fields("yearstdate")
        YearEdDate = rsmain.Fields("yeareddate")
        
        If gYearcode <> "" Then
            YearStDate = "01-Apr-" + Right(gYearcode, 4)
            YearEdDate = "31-Mar-" + Right(CStr(Val(gYearcode) + 1), 4)
        End If
        gNature001 = rsmain.Fields("nature001")
        gnTfatSet = rsmain.Fields("ntfatset")
        gDataBaseGenStr = gnTfatSet + ".dbo."
        'mPwd = IIf(IsNull(rsmain!Password) = True, "", rsmain!Password)
    End If
    'gYearcode = findyearcode(Yearstdate)
    rsmain.Close
    CnnDatabase.Close
    Dim mconnstr As String
    
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;server=" + msqlserver + ";Initial Catalog=" + mDataBase + ";Password = " + IIf(Trim(mPwd) <> "", " '" + mPwd + "'", "") + ";Trust Server Certificate=True;"
    CnnDatabase.ConnectionString = mconnstr
    CnnDatabase.Open
    CnnDatabase.CommandTimeout = 500
    controlparachecking
    If Dir(App.Path + "\KnackPackaging.inf") <> "" Then gKnack = True
    
    companynm
    
    deleteunusetemp
    
    Load frmmain
    frmmain.WindowState = vbMaximized
    frmmain.Show
    
    'FrmPassWord.Show
End Sub

Public Function formsetting(mFormOpen As Form)
    Dim mfheight As Integer
    Dim mfwidth As Integer
    mfheight = frmmain.StatusBar1.Top
    mfwidth = frmmain.Width
    mFormOpen.Height = mfheight - 500
    mFormOpen.Width = mfwidth - 500
    
End Function

Public Function formcenter(mFormOpen As Form)
    Dim mfheight As Integer
    Dim mfwidth As Integer
    mfheight = frmmain.StatusBar1.Top
    mfwidth = frmmain.Width
    mFormOpen.Top = ((mfheight - mFormOpen.Height) / 2)
    mFormOpen.Left = ((mfwidth - mFormOpen.Width) / 2)
End Function

Public Function nullvalueupd(msqlstr As String)
    Dim rstable As New ADODB.Recordset
    Dim mtotalfld As Integer
    rstable.CursorLocation = adUseClient
    rstable.Open msqlstr, CnnDatabase, adOpenKeyset, adLockPessimistic
    If rstable.EOF = False Then
        mtotalfld = rstable.Fields.Count
        Dim i As Integer
        For i = 0 To mtotalfld - 1
            If IsNull(rstable.Fields(i)) = True Then
                If rstable.Fields(i).Type = 200 Then 'varchar
                    rstable.Fields(i) = ""
                ElseIf rstable.Fields(i).Type = 6 Then 'money
                    rstable.Fields(i) = 0
                ElseIf rstable.Fields(i).Type = 5 Then 'float
                    rstable.Fields(i) = 0
                ElseIf rstable.Fields(i).Type = 3 Then 'int
                    rstable.Fields(i) = 0
                ElseIf rstable.Fields(i).Type = 135 Then 'datetime
                    rstable.Fields(i) = "01/01/1900"
                ElseIf rstable.Fields(i).Type = 131 Then 'numeric
                    rstable.Fields(i) = 0
                ElseIf rstable.Fields(i).Type = 201 Then 'text
                    rstable.Fields(i) = ""
                ElseIf rstable.Fields(i).Type = 11 Then 'bit
                    rstable.Fields(i) = 0
                ElseIf rstable.Fields(i).Type = 2 Then 'smallint
                    rstable.Fields(i) = 0
                ElseIf rstable.Fields(i).Type = 17 Then 'tinyint
                    rstable.Fields(i) = 0
                End If
            End If
        Next
        rstable.Update
    End If
    rstable.Close
End Function

Public Function nullvalueupdloop(msqlstr As String)
    Dim rstable As New ADODB.Recordset
    Dim mtotalfld As Integer
    rstable.CursorLocation = adUseClient
    rstable.Open msqlstr, CnnDatabase, adOpenKeyset, adLockPessimistic
    If rstable.EOF = False Then
        Dim i As Integer
        mtotalfld = rstable.Fields.Count
        rstable.MoveFirst
        Do Until rstable.EOF
            For i = 0 To mtotalfld - 1
                If IsNull(rstable.Fields(i)) = True Then
                    If rstable.Fields(i).Type = 200 Then 'varchar
                        rstable.Fields(i) = ""
                    ElseIf rstable.Fields(i).Type = 6 Then 'money
                        rstable.Fields(i) = 0
                    ElseIf rstable.Fields(i).Type = 5 Then 'float
                        rstable.Fields(i) = 0
                    ElseIf rstable.Fields(i).Type = 3 Then 'int
                        rstable.Fields(i) = 0
                    ElseIf rstable.Fields(i).Type = 135 Then 'datetime
                        rstable.Fields(i) = "01/01/1900"
                    ElseIf rstable.Fields(i).Type = 131 Then 'numeric
                        rstable.Fields(i) = 0
                    ElseIf rstable.Fields(i).Type = 201 Then 'text
                        rstable.Fields(i) = ""
                    ElseIf rstable.Fields(i).Type = 11 Then 'bit
                        rstable.Fields(i) = 0
                    ElseIf rstable.Fields(i).Type = 2 Then 'smallint
                        rstable.Fields(i) = 0
                    ElseIf rstable.Fields(i).Type = 17 Then 'tinyint
                        rstable.Fields(i) = 0
                    End If
                End If
            Next
            rstable.Update
            rstable.MoveNext
        Loop
    End If
    rstable.Close
End Function

Private Function typechecking()
    'Name adatetime  Type  135
    'Name adecimal  Type  131
    'Name afloat  Type  5
    'Name aint  Type  3
    'Name amoney  Type  6
    'Name anchar  Type  130
    'Name antext  Type  203
    'Name anumeric  Type  131
    'Name anvarchar  Type  202
    'Name asmalldatetime  Type  135
    'Name asmallint  Type  2
    'Name asmallmoney  Type  6
    'Name atext  Type  201
End Function

Public Function FindDocno(ByVal msqlstr As String)
    Dim rssrl As New ADODB.Recordset
    Dim msrl As String
    rssrl.CursorLocation = adUseClient
    rssrl.Open msqlstr, CnnDatabase, adOpenStatic, adLockReadOnly
    If rssrl.EOF = False Then
        msrl = rssrl.Fields("srl")
    End If
    rssrl.Close
    If (Val(msrl) + 1) > 99999 And (Val(msrl) + 1) < 1000000 Then msrl = Trim(Str(Val(msrl) + 1))
    If (Val(msrl) + 1) > 9999 And (Val(msrl) + 1) < 100000 Then msrl = "0" + Trim(Str(Val(msrl) + 1))
    If (Val(msrl) + 1) > 999 And (Val(msrl) + 1) < 10000 Then msrl = "00" + Trim(Str(Val(msrl) + 1))
    If (Val(msrl) + 1) > 99 And (Val(msrl) + 1) < 1000 Then msrl = "000" + Trim(Str(Val(msrl) + 1))
    If (Val(msrl) + 1) > 9 And (Val(msrl) + 1) < 100 Then msrl = "0000" + Trim(Str(Val(msrl) + 1))
    If (Val(msrl) + 1) < 10 Then msrl = "00000" + Trim(Str(Val(msrl) + 1))
    FindDocno = msrl
End Function

Public Function txtboxenablefalsetagwise(formopen As Form, mtag As String)
    Dim NewControl As Object
    For Each NewControl In formopen.Controls
        If TypeOf NewControl Is TextBox Then
            If NewControl.Tag = mtag Then
                NewControl.Enabled = False
            End If
        End If
    Next
End Function

Public Function txtboxvisiblefalsetagwise(formopen As Form, mtag As String)
    Dim NewControl As Object
    For Each NewControl In formopen.Controls
        If TypeOf NewControl Is TextBox Then
            If NewControl.Tag = mtag Then
                NewControl.Visible = False
            End If
        End If
    Next
End Function

Public Function txtboxvisibletruetagwise(formopen As Form, mtag As String)
    Dim NewControl As Object
    For Each NewControl In formopen.Controls
        If TypeOf NewControl Is TextBox Then
            If NewControl.Tag = mtag Then
                NewControl.Visible = True
            End If
        End If
    Next
End Function

Public Function txtboxenabletruetagwise(formopen As Form, mtag As String)
    Dim NewControl As Object
    For Each NewControl In formopen.Controls
        If TypeOf NewControl Is TextBox Then
            If NewControl.Tag = mtag Then
                NewControl.Enabled = True
            End If
        End If
    Next
End Function

'Public Function lockcontroltagwise(formopen As Form, mEnable As Boolean, mtag As String)
'    Dim NewControl As Control
'    If mEnable = False Then
'        For Each NewControl In formopen.Controls
'            If (TypeOf NewControl Is TextBox Or TypeOf NewControl Is CommandButton Or TypeOf NewControl Is MSHFlexGrid Or TypeOf NewControl Is ComboBox Or TypeOf NewControl Is OptionButton) And NewControl.Tag = mtag Then
'                NewControl.Enabled = False
'            End If
'            If TypeOf NewControl Is MSHFlexGrid And NewControl.Tag = mtag Then
'                NewControl.Enabled = False
'            End If
'            If TypeOf NewControl Is datecontrol And NewControl.Tag = mtag Then
'                NewControl.lockdate
'            End If
'        Next
'    Else
'        For Each NewControl In formopen.Controls
'            If (TypeOf NewControl Is TextBox Or TypeOf NewControl Is CommandButton Or TypeOf NewControl Is MSHFlexGrid Or TypeOf NewControl Is ComboBox Or TypeOf NewControl Is OptionButton) And NewControl.Tag = mtag Then
'                NewControl.Enabled = True
'            End If
'            If TypeOf NewControl Is MSHFlexGrid And NewControl.Tag = mtag Then
'                NewControl.Enabled = True
'            End If
'            If TypeOf NewControl Is datecontrol And NewControl.Tag = mtag Then
'                NewControl.opendate
'            End If
'        Next
'    End If
'End Function

Public Function comboboxadd(cmbdata As ComboBox, rsData As ADODB.Recordset, fldname As String, Optional zerofill As Integer = 0)
    If rsData.EOF = False Then
        rsData.MoveFirst
        cmbdata.Clear
        Do Until rsData.EOF
            cmbdata.AddItem rsData.Fields(fldname)
            rsData.MoveNext
        Loop
    End If
End Function

Public Function comboboxaddfromdata(cmbdata As ComboBox, msqlstr As String, fldname As String)
    cmbdata.Clear
    Dim rscnn As New ADODB.Recordset
    rscnn.CursorLocation = adUseClient
    rscnn.Open msqlstr, CnnDatabase, adOpenKeyset, adLockReadOnly
    If rscnn.EOF = False Then
        rscnn.MoveFirst
        If fldname <> "" Then
            Do Until rscnn.EOF
                cmbdata.AddItem rscnn.Fields(fldname)
                rscnn.MoveNext
            Loop
        Else
            Do Until rscnn.EOF
                cmbdata.AddItem rscnn.Fields(0)
                rscnn.MoveNext
            Loop
        End If
    End If
    rscnn.Close
End Function

Public Function listboxaddfromdata(lstbox As ListBox, msqlstr As String, fldname As String)
    lstbox.Clear
    Dim rscnn As New ADODB.Recordset
    rscnn.CursorLocation = adUseClient
    rscnn.Open msqlstr, CnnDatabase, adOpenKeyset, adLockReadOnly
    If rscnn.EOF = False Then
        rscnn.MoveFirst
        Do Until rscnn.EOF
            lstbox.AddItem rscnn.Fields(fldname)
            rscnn.MoveNext
        Loop
    End If
    rscnn.Close
End Function

Public Function FindValue(ByVal msqlstr As String)
    On Error GoTo mError
    Dim Rs As New ADODB.Recordset
    FindValue = ""
    Rs.CursorLocation = adUseClient
    Rs.Open msqlstr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.RecordCount > 0 Then FindValue = Rs.Fields(0)
    If IsNull(FindValue) = True Then FindValue = ""
    Rs.Close
mError:
    If Err.Number <> 0 Then MsgBox Err.Description
End Function

Public Function txtboxtextblank(formopen As Form)
    Dim NewControl As Control
    For Each NewControl In formopen.Controls
        If TypeOf NewControl Is TextBox Then
            NewControl.Text = ""
        End If
    Next
End Function

Public Function txtboxtextblanktagwise(formopen As Form, mtag As String)
    Dim NewControl As Control
    For Each NewControl In formopen.Controls
        If TypeOf NewControl Is TextBox And NewControl.Tag = mtag Then
            NewControl.Text = ""
        End If
    Next
End Function

Public Function findyearcode(ByVal mDocDate As String)
    findyearcode = "0010104" + Trim(Str(Year(mDocDate)))
End Function

Public Function numtxt(keyvalue As Integer, keystring As TextBox)
    If InStr(1, keystring.Text, ".") = 0 Then If Val(keystring.Text) = 0 Then keystring.Text = ""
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
        Else
            keyvalue = 0
        End If
    End If
End Function

Public Function numtxtnodec(keyvalue As Integer, keystring As TextBox)
    If Val(keystring.Text) = 0 Then keystring.Text = ""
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
        keyvalue = 0
    End If
End Function

Public Function getprefix(ByVal mprefixstyle As String, ByVal mDocDate As String)
    getprefix = ""
    If mprefixstyle = "M" Then getprefix = "        "
End Function

Public Function FindSno(ByVal mSno As String)
    If (Val(mSno) + 1) > 9999 And (Val(mSno) + 1) < 100000 Then mSno = Trim(Str(Val(mSno) + 1))
    If (Val(mSno) + 1) > 999 And (Val(mSno) + 1) < 10000 Then mSno = "0" + Trim(Str(Val(mSno) + 1))
    If (Val(mSno) + 1) > 99 And (Val(mSno) + 1) < 1000 Then mSno = "00" + Trim(Str(Val(mSno) + 1))
    If (Val(mSno) + 1) > 9 And (Val(mSno) + 1) < 100 Then mSno = "000" + Trim(Str(Val(mSno) + 1))
    If (Val(mSno) + 1) < 10 Then mSno = "0000" + Trim(Str(Val(mSno) + 1))
    FindSno = mSno
End Function

Public Function unitconversionfind(xitemcode As String, xunit As String, lblunit1 As Label, txtfactor As TextBox, lbloperator As Label, txtqty1 As TextBox)
    Dim rsFind As New ADODB.Recordset
    rsFind.CursorLocation = adUseClient
    rsFind.Open "select * from unitconversion where code='" + xitemcode + "' and unit1code<>'" + xunit + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsFind.EOF = False Then
        lblunit1.Caption = rsFind.Fields("unit1code")
        txtfactor.Text = rsFind.Fields("factor1")
        lbloperator.Caption = rsFind.Fields("operator1")
        txtqty1.Visible = True
        
        lblunit1.Visible = True
        txtfactor.Visible = True
        lbloperator.Visible = True
    Else
        lblunit1.Visible = False
        txtfactor.Visible = False
        lbloperator.Visible = False
        txtqty1.Visible = False
    End If
    rsFind.Close
End Function

Public Function unitconversion(txtfactor As TextBox, lbloperator As Label, txtqty As TextBox, txtqty1 As TextBox, xqty As Integer, xunit1 As String, xunit2 As String)
    If xunit2 = "" Then Exit Function
    If xunit1 = xunit2 Then Exit Function
    If xqty = 1 Then
        If lbloperator.Caption = "/" Then txtqty.Text = Val(txtqty1.Text) * Val(txtfactor.Text)
        If lbloperator.Caption = "-" Then txtqty.Text = Val(txtqty1.Text) + Val(txtfactor.Text)
        If lbloperator.Caption = "+" Then txtqty.Text = Val(txtqty1.Text) - Val(txtfactor.Text)
        If lbloperator.Caption = "*" Then txtqty.Text = Val(txtqty1.Text) / Val(txtfactor.Text)
    Else
        If lbloperator.Caption = "*" Then txtqty1.Text = Val(txtqty.Text) * Val(txtfactor.Text)
        If lbloperator.Caption = "+" Then txtqty1.Text = Val(txtqty.Text) + Val(txtfactor.Text)
        If lbloperator.Caption = "-" Then txtqty1.Text = Val(txtqty.Text) - Val(txtfactor.Text)
        If lbloperator.Caption = "/" Then txtqty1.Text = Val(txtqty.Text) / Val(txtfactor.Text)
    End If
End Function

Public Function TempFileCreate(ByVal xbasetable As String, xSqlstr As String)
    TempFileCreate = ""
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open "select max(name) as name from sysobjects where name like '%TempOth%'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.EOF = False Then
       TempFileCreate = Mid(Rs.Fields("name"), 8, Len(Rs.Fields("name")) - 1)
    End If
    Rs.Close
    If TempFileCreate <> "" Then
        TempFileCreate = "TempOth" + Trim(Str(Val(TempFileCreate) + 1))
    Else
        TempFileCreate = "TempOth10001"
    End If
    Rs.CursorLocation = adUseClient
    If TempFileCreate <> "" Then
        If xSqlstr = "" Then
            Rs.Open "select * into " + TempFileCreate + " from " + xbasetable + " where 1=2", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        Else
            Rs.Open "select * into " + TempFileCreate + " from " + xbasetable + " where " + xSqlstr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        End If
    End If
End Function

Public Function TempFileGetName() As String
    TempFileGetName = FindValue("select max(name) as name from sysobjects where name like '%TempOth%'")
    If TempFileGetName <> "" Then TempFileGetName = Mid(TempFileGetName, 8, Len(TempFileGetName) - 1)
    If TempFileGetName <> "" Then
        TempFileGetName = "TempOth" + Trim(Str(Val(TempFileGetName) + 1))
    Else
        TempFileGetName = "TempOth10001"
    End If
End Function

Public Function tempfiledelete(ByVal xtable As String)
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open "select name from sysobjects where name='" + xtable + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.EOF = False Then
        Rs.Close
        Rs.CursorLocation = adUseClient
        Rs.Open "drop table " + xtable, CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
    Else
        Rs.Close
    End If
End Function

Public Function griddataentrysetting(xrepcode As String, xSqlstr As String, xgrid As MSHFlexGrid)
    xgrid.Cols = 2
    xgrid.Rows = 2
    xgrid.FixedCols = 1
    xgrid.FixedRows = 1
    
    Dim xrepstr As String
    Dim rsRep As New ADODB.Recordset
    Dim rsData As New ADODB.Recordset
    Dim msortedon As String
    msortedon = FindValue("select sortedon from " + gnTfatSet + ".dbo.tfatsearch where code='" + xrepcode + "' and sno=0 order by sno")
    rsRep.CursorLocation = adUseClient
    rsRep.Open "select * from " + gnTfatSet + ".dbo.tfatsearch where code='" + xrepcode + "' and sno<>0 order by sno", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsRep.EOF = False Then
        xrepstr = "select "
        rsRep.MoveFirst
        Do Until rsRep.EOF
            If Mid(rsRep.Fields("ColField"), 1, 1) = "~" Then
                xrepstr = xrepstr + " '' as rs" + Trim(Str(rsRep.Fields("sno"))) + ","
            Else
                If Trim(rsRep.Fields("ColField")) <> "" Then
                    xrepstr = xrepstr + rsRep.Fields("ColField") + "  as rs" + Trim(Str(rsRep.Fields("sno"))) + ","
                Else
                    xrepstr = xrepstr + "'' as rs" + Trim(Str(rsRep.Fields("sno"))) + ","
                End If
            End If
            rsRep.MoveNext
        Loop
          
        If xrepstr <> "" Then
            xrepstr = Mid(xrepstr, 1, Len(xrepstr) - 1)
            xrepstr = xrepstr + " " + xSqlstr
            rsRep.MoveFirst
            If Trim(msortedon) <> "" Then xrepstr = xrepstr + " order by " + msortedon
            rsData.CursorLocation = adUseClient
            rsData.Open xrepstr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
            If rsData.EOF = False Then
                Set xgrid.DataSource = rsData
                rsRep.MoveFirst
                Dim mx As Integer
                mx = 1
                Do Until rsRep.EOF
                    xgrid.TextMatrix(0, Trim(Str(rsRep.Fields("sno")))) = rsRep.Fields("colhead")
                    If rsRep.Fields("ishidden") = True Then
                        xgrid.ColWidth(Trim(Str(rsRep.Fields("sno")))) = 0
                    Else
                        xgrid.ColWidth(Trim(Str(rsRep.Fields("sno")))) = rsRep.Fields("ColWidth")
                    End If
                    rsRep.MoveNext
                Loop
            Else
                Call griddataentryheadingset(xrepcode, xgrid)
            End If
            rsData.Close
        End If
    End If
    rsRep.Close
    xgrid.FixedRows = 1
    xgrid.FixedCols = 1
    xgrid.ColWidth(0) = 0
End Function

Public Function griddataentryheadingset(xrepcode1 As String, xgrid1 As MSHFlexGrid)
    xgrid1.Cols = 2
    xgrid1.Rows = 2
    Dim xrepstr1 As String
    Dim rsrep1 As New ADODB.Recordset
    Dim rsdata1 As New ADODB.Recordset
    rsrep1.CursorLocation = adUseClient
    rsrep1.Open "select * from " + gnTfatSet + ".dbo.TfatSearch where code='" + xrepcode1 + "' and sno<>0 order by sno", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsrep1.EOF = False Then
        xrepstr1 = "select "
        rsrep1.MoveFirst
        Dim mx1 As Integer
        Do Until rsrep1.EOF
            xgrid1.Cols = xgrid1.Cols + 1
            mx1 = xgrid1.Cols - 1
            xgrid1.TextMatrix(0, mx1) = rsrep1.Fields("colhead")
            xgrid1.ColWidth(mx1) = rsrep1.Fields("ColWidth")
            rsrep1.MoveNext
        Loop
    End If
    rsrep1.Close
    xgrid1.FixedRows = 1
    xgrid1.FixedCols = 1
    xgrid1.ColWidth(0) = 0
End Function

Public Function gridrowcolorgreen(GridRep As MSHFlexGrid, xrow As Integer)
    Dim i As Integer
    Dim x As Integer
    For x = 0 To GridRep.Cols - 1
        GridRep.Row = xrow
        GridRep.Col = x
        If GridRep.CellBackColor = vbGreen Then
            GridRep.CellBackColor = vbWhite
        Else
            GridRep.CellBackColor = vbGreen
        End If
    Next
End Function

Public Function controlparachecking()
    'Dim rscontrol As New ADODB.Recordset
    'rscontrol.CursorLocation = adUseClient
    'rscontrol.Open "select * from controlpara where branch='HO' order by memoryvar", cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    'If rscontrol.EOF = False Then
    '   For i = 1 To rscontrol.RecordCount
    '       gsExciseDec = rscontrol.Fields("gsExciseDec")
    '   Next
    'End If
    'rscontrol.Close
    gsExciseDec = Val(FindValue("select isnull(valu,0) from controlpara where branch='HO' and memoryvar='gsExciseDec'"))
End Function

Public Function tempfileallocation()
    tempfileallocation = ""
    Dim Rs As New ADODB.Recordset
    Dim msqlstr As String
    Rs.CursorLocation = adUseClient
    Rs.Open "select max(name) as name from sysobjects where name like '%TempOth%'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.EOF = False Then
        tempfileallocation = Mid(Rs.Fields("name"), 8, Len(Rs.Fields("name")) - 1)
    End If
    Rs.Close
    If tempfileallocation <> "" Then
        tempfileallocation = "TempOth" + Trim(Str(Val(tempfileallocation) + 1))
    Else
        tempfileallocation = "TempOth10001"
    End If
    Rs.CursorLocation = adUseClient
    Rs.Open "SELECT Name From Allocations GROUP BY Name", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.EOF = False Then
        msqlstr = "create table " + tempfileallocation + " ("
        Rs.MoveFirst
        Do Until Rs.EOF
            If Trim(Rs.Fields("name").Value) <> "" Then
                msqlstr = msqlstr + Rs.Fields("name") + " float(8),"
            End If
            Rs.MoveNext
        Loop
    End If
    Rs.Close
    If msqlstr <> "" Then msqlstr = Mid(msqlstr, 1, Len(msqlstr) - 1) + ",qty float(8),qty2 float(8),type varchar(3),prefix varchar(8),srl varchar(10),yearcode varchar(12),sno varchar(5))"
    If tempfileallocation <> "" And msqlstr <> "" Then
        Rs.CursorLocation = adUseClient
        Rs.Open msqlstr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    End If
End Function

Public Function deleteunusetemp()
    Dim rstempdt As New ADODB.Recordset
    Dim mcrdt As String
    rstempdt.CursorLocation = adUseClient
    rstempdt.Open "select dateadd(day, - 1, GETDATE()) as docdate", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rstempdt.EOF = False Then
        mcrdt = Format(rstempdt.Fields("docdate"), "mm/dd/yyyy")
    End If
    rstempdt.Close
    If mcrdt <> "" Then
        Dim rstemp As New ADODB.Recordset
        rstempdt.CursorLocation = adUseClient
        rstempdt.Open "select name from sysobjects where substring(name,1,7)='TempOth' and crdate<='" + mcrdt + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        If rstempdt.EOF = False Then
            Do Until rstempdt.EOF
                rstemp.CursorLocation = adUseClient
                rstemp.Open "drop table " + rstempdt.Fields("name"), CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
                rstempdt.MoveNext
            Loop
        End If
        rstempdt.Close
    End If
End Function

Public Function lastserialupdate(xYearCode As String, xtype As String, xPrefix As String, xsrl As String, xtouchvalue As Currency, xauthorise As String, xauthids As String, xenteredby As String)
    Dim rslastsrl As New ADODB.Recordset
    rslastsrl.CursorLocation = adUseClient
    rslastsrl.Open "select * from lastserial where branch='" + gBranch + "' and yearcode='" + xYearCode + "' and type='" + xtype + "' and prefix='" + xPrefix + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
    If rslastsrl.EOF = False Then
        rslastsrl.Fields("srl") = xsrl
        rslastsrl.Fields("touchvalue") = xtouchvalue
        rslastsrl.Update
        rslastsrl.Close
    Else
        rslastsrl.Close
        rslastsrl.CursorLocation = adUseClient
        rslastsrl.Open "select * from lastserial where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        With rslastsrl
            .AddNew
            !Branch = gBranch
            !Type = xtype
            !Prefix = xPrefix
            !SRL = xsrl
            !Locked = False
            !TouchValue = xtouchvalue
            !Authorise = xauthorise
            !Authids = xauthids
            !YearCode = xYearCode
            !HWserial = gHWSerial
            !HWserial2 = gHWSerial2
            !EnteredBy = xenteredby
            .Update
        End With
        rslastsrl.Close
    End If
End Function

Public Function NullValueChange(xdatabase As ADODB.Recordset)
    Dim i As Integer, mTouchValue As Double
    mTouchValue = GetTouchValue
    For i = 1 To xdatabase.Fields.Count - 1
        If xdatabase.Fields(i).Type = 200 Then 'varchar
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
        ElseIf xdatabase.Fields(i).Type = 17 Then 'tinyint
            xdatabase.Fields(i) = 0
        End If
        
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL" Then xdatabase.Fields(i).Value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL2" Then xdatabase.Fields(i).Value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "AUTHIDS" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "AUTHORISE" Then xdatabase.Fields(i).Value = "A00"
        If UCase(xdatabase.Fields(i).Name) = "ENTEREDBY" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "BRANCH" Then xdatabase.Fields(i).Value = gBranch
        If UCase(xdatabase.Fields(i).Name) = "TOUCHVALUE" Then xdatabase.Fields(i).Value = mTouchValue
    Next
End Function

Public Function GetStock(mCode As String, mStoreName As String, mStoreCode As String, Optional mAllocStr As String = "", Optional mWONumber As String = "") As Double
    On Error GoTo mError
    If mCode = "" Then Exit Function
    If mStoreCode = "" Then mStoreCode = FindValue("Select IsNull(Code,'') from Stores where Name='" + mStoreName + "' and Branch='" + gBranch + "'")
    If Trim(mAllocStr) <> "" Then
        If Mid(UCase(Trim(mAllocStr)), 1, 3) <> "AND" Then mAllocStr = " And " + mAllocStr
    End If
    Dim mdec As Integer
    mdec = Val(FindValue("Select IsNull(NoofDecimal,0) from UnitMaster where ShortName=(Select Top 1 IsNull(Unit,'') From ItemMaster where Code='" + mCode + "')"))
    GetStock = FindValue("Select IsNull(sum(Qty)," + CStr(mdec) + ") from stock where Code='" + mCode + "' and Store='" + mStoreCode + "' And Left(Authorise,1)='A' And NotInStock=0  " + mAllocStr)
    If Trim(mWONumber) <> "" Then
        GetStock = GetStock + FindValue("Select IsNull(sum(Qty)," + CStr(mdec) + ") from stockReserve where Code='" + mCode + "' and CloseFlag=0 And CancFlag=0 and YearCode='" + Left(mWONumber, 11) + "' And Branch='" + gBranch + "' and Type='" + Mid(mWONumber, 12, 3) + "' and Prefix='" + Mid(mWONumber, 15, 8) + "' and Srl='" + Mid(mWONumber, 23) + "' " + mAllocStr)
    End If
mError:
    If Err.Number <> 0 Then MsgBox Err.Description
End Function

Public Function DeleteData(xbasetable As String, xSqlstr As String, Optional xCond As String)
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    If xSqlstr = "" Then
        'rs.Open "Delete from " + xbasetable + IIf(Trim(xCond) <> "", " Where " + xCond, ""), CnnDatabase, adOpenKeyset, adLockOptimistic, adCmdText
        xSqlstr = "Delete From " + xbasetable + IIf(Trim(xCond) <> "", " Where " + xCond, "")
        Rs.Open xSqlstr, CnnDatabase, adOpenDynamic, adLockReadOnly
    Else
        Rs.Open xSqlstr, CnnDatabase, adOpenKeyset, adLockOptimistic, adCmdText
    End If
End Function

Public Function pointerglass()
    Screen.MousePointer = vbHourglass
End Function

Public Function pointerdefault()
    Screen.MousePointer = vbDefault
End Function

Public Function companynm()
    If gHWSerial = "SPL074" Or gHWSerial = "SPL079" Then
        gCompany = "SURAJ"
        frmmain.Caption = "Suraj Stainless Ltd."
    ElseIf gHWSerial = "SPL076" Then
        gCompany = "PARIKH"
        frmmain.Caption = "Parikh Packaging Pvt. Ltd."
    ElseIf gHWSerial = "SPL075" And gKnack = True Then
        gCompany = "KNACK"
        frmmain.Caption = "Knack Packaging"
    End If
    
    'If gKnack = True Then
     '   frmmain.Caption = "Knack Packaging"
      '  gCompany = "KNACK"
   ' End If
End Function

Public Function docnofillzero(xdocno As String, xnozero As Integer)
    If Len(xdocno) < xnozero Then
        docnofillzero = ""
        docnofillzero = xdocno
        Do While Len(docnofillzero) <> xnozero
            docnofillzero = "0" + docnofillzero
        Loop
    Else
        docnofillzero = xdocno
    End If
End Function

Public Function OpenRsAdd(ByVal xRs As ADODB.Recordset, ByVal xdatabase As String, ByVal xSqlstr As String)
    xRs.CursorLocation = adUseClient
    xRs.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xdatabase + " where 1=2"), CnnDatabase, adOpenDynamic, adLockOptimistic, adCmdText
End Function

Public Function OpenRsView(ByVal xRs As ADODB.Recordset, ByVal xdatabase As String, Optional ByVal xCond As String, Optional ByVal xSqlstr As String, Optional XFld As String = "")
    xRs.CursorLocation = adUseClient
    xRs.Open IIf(xSqlstr <> "", xSqlstr, "Select " + IIf(XFld <> "", XFld, "*") + " from " + xdatabase + IIf(xCond <> "", " where " + xCond, "")), CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
End Function

Public Function OpenRsChange(ByVal xRs As ADODB.Recordset, ByVal xdatabase As String, ByVal xCond As String, Optional ByVal xSqlstr As String, Optional XFld As String = "")
    xRs.CursorLocation = adUseClient
    xRs.Open IIf(xSqlstr <> "", xSqlstr, "Select " + IIf(XFld <> "", XFld, "*") + " from " + xdatabase + IIf(xCond <> "", " where " + xCond, "")), CnnDatabase, adOpenKeyset, adLockOptimistic, adCmdText
End Function

Public Function DropTable(ByVal xtable As String)
    On Error Resume Next
    CnnDatabase.Execute "Drop Table " + xtable
End Function

Public Function ReadFile(ByVal xFile As String, xPath As String) As String
'    ReadFile = ""
'    Dim MyChar
'    MyChar = ""
'    On Error GoTo mfilenotfound
'    Open xPath + xFile For Input As #1 ' Open file.
'    Do While Not EOF(1)   ' Loop until end of file.
'        MyChar = Input(1, #1)   ' Get one character.
'        ReadFile = ReadFile + MyChar
'        Debug.Print MyChar
'    Loop
'    Close #1   ' Close file.
'mfilenotfound:
'    ReadFile = ""
    
    If Dir(xPath + xFile, vbHidden) = "" Then Exit Function
    Open xPath + xFile For Input As #1
    On Error Resume Next    ' to avoid input past eof error
    Input #1, ReadFile
    On Error GoTo 0
    Close #1

End Function

Public Function xFileExist(ByVal xFileName As String) As Boolean
    xFileExist = False
    Dim fso, f, s
    Set fso = CreateObject("Scripting.FileSystemObject")
    On Error GoTo mfilenotfound
    Set f = fso.GetFile(xFileName)
    s = f.Path & "<br>"
    s = s & "Created: " & f.DateCreated & "<br>"
    s = s & "Last Accessed: " & f.DateLastAccessed & "<br>"
    s = s & "Last Modified: " & f.DateLastModified
    If s <> "" Then xFileExist = True
mfilenotfound:
End Function

Public Function SplitValue(ByVal xSplitChar As String, ByVal xvalue As String)
    If Trim(xvalue) = "" Then Exit Function
    SplitValue = ""
    Dim mStr As String
    mStr = Trim(xvalue)
    If InStr(1, mStr, xSplitChar) <> 0 Then
        Do While mStr <> ""
            If InStr(1, mStr, xSplitChar) <> 0 Then
                SplitValue = SplitValue + "'" + Mid(mStr, 1, InStr(1, mStr, xSplitChar) - 1) + "',"
                mStr = Mid(mStr, InStr(1, mStr, xSplitChar) + 1, Len(mStr))
            Else
                If mStr <> "" Then
                    SplitValue = SplitValue + "'" + mStr + "',"
                    mStr = ""
                Else
                    mStr = ""
                End If
            End If
        Loop
    Else
        SplitValue = "'" + xvalue + "',"
    End If
    If SplitValue <> "" Then SplitValue = Mid(SplitValue, 1, Len(SplitValue) - 1)
End Function
    
Public Function TouchValueGet() As Currency
    Dim mTouchdate As String
    Dim mTouchValue As String
    mTouchValue = FindValue("Select GetDate()")
    mTouchdate = Format(mTouchValue, "dd/mm/yyyy")
    mTouchValue = Format(mTouchValue, "hh:mm:ss")
    mTouchValue = Mid(mTouchdate, 7, 4) + Mid(mTouchdate, 4, 2) + Mid(mTouchdate, 1, 2) + Mid(mTouchValue, 1, 2) + Mid(mTouchValue, 4, 2)
    TouchValueGet = Val(mTouchValue)
End Function

Public Function GetNegStock(ByVal mNegStock As String)
    GetNegStock = ""
    If mNegStock = "R" Then
        If mNegStock = "R" Then GetNegStock = IIf(FindValue("Select Valu from ControlPara where MemoryVar='gpNegStock' and branch='" + gBranch + "'") = 1, "R", "")
        If mNegStock = "R" Then GetNegStock = IIf(FindValue("Select Valu from ControlPara where MemoryVar='gpNegWarn' and branch='" + gBranch + "'") = 1, "W", "R")
    End If
End Function

Public Function GetNegStockItem(ByVal mNegStock As String, ByVal mItemCode As String, Optional mAllocation As String) As String
    GetNegStockItem = ""
    If mNegStock <> "" Then GetNegStockItem = IIf(FindValue("Select Availability from ItemMaster where Code='" + mItemCode + "'") = True, "Y", "")
End Function

Public Function AuditTrailSave(mTouchValue As Double, mEntryDate As String, mtype As String, mprefix As String, msrl As String, mDocDate As String, mOpMode As String, mParty As String, mOption As String, mAmt As Currency, mAuthorise As String)
    Dim rsAudit As New ADODB.Recordset
    With rsAudit
        .CursorLocation = adUseClient
        .Open "Select * from " + gnTfatSet + ".Dbo.AuditTrail where 1=2", CnnDatabase, adOpenKeyset, adLockOptimistic, adCmdText
        .AddNew
        NullValueChange rsAudit
        !TouchValue = mTouchValue
        !Ids = gUser
        !EntryDate = mEntryDate
        !Type = mtype
        !Prefix = mprefix
        !SRL = msrl
        !Docdate = mDocDate
        !Amt = mAmt
        !Branch = gBranch
        !CompCode = "001"
        !Opmode = Left(mOpMode, 1)
        !PARTY = mParty
        !OptionName = mOption
        Dim WorkStation As String
    WorkStation = FindValue("SELECT SERVERPROPERTY('MachineName') AS MachineName")
        !WorkStation = WorkStation
        !Authorise = IIf(Trim(mAuthorise) <> "", mAuthorise, "A00")
        !Authids = gUser
        !HWserial = gHWSerial
        .Update
        .Close
    End With
End Function

Public Function GridColorCmdButton(GridRep As MSHFlexGrid, cmdButton As CommandButton)
    Dim i As Integer
    Dim x As Integer
    With GridRep
        For i = .FixedRows To .Rows - 1
            .Row = i
            For x = 1 To .Cols - 1
                .Col = x
                If cmdButton.Caption = "&Select All" Then
                    .CellBackColor = vbGreen
                Else
                    .CellBackColor = vbWhite
                End If
            Next
        Next
    End With
    If cmdButton.Caption = "&Select All" Then
        cmdButton.Caption = "&Unselect All"
    Else
        cmdButton.Caption = "&Select All"
    End If
End Function

Public Function FetchAllocation(mRs As ADODB.Recordset)
    Dim i As Integer
    FetchAllocation = ""
    If mRs.RecordCount > 0 Then
        For i = 0 To mRs.Fields.Count - 1
            If UCase(Left(mRs.Fields(i).Name, 1)) = "X" And Trim(mRs.Fields(i).Name) <> "" Then
                FetchAllocation = FetchAllocation + " And " + mRs.Fields(i).Name + "='" + mRs.Fields(i) + "'"
            End If
        Next
    End If
End Function

Public Function PostSaveQuery(mYearCode As String, mBranch As String, mtype As String, mprefix As String, msrl As String)
    Dim mQuery As String
    mQuery = UCase(Trim(FindValue("Select IsNull(PostSave,'') from Doctypes where Code='" + mtype + "' and Branch='" + mBranch + "'")))
    'update stock set store='100035' where branch='~BrancH' and type='~Type' and Prefix='~Prefix' and srl='~Srl'
    If mQuery = "" Then Exit Function
    Dim mStr As String, i As Integer
    mQuery = Replace(mQuery, "~BRANCH", mBranch)
    mQuery = Replace(mQuery, "~YEARCODE", mYearCode)
    mQuery = Replace(mQuery, "~TYPE", mtype)
    mQuery = Replace(mQuery, "~PREFIX", mprefix)
    mQuery = Replace(mQuery, "~SRL", msrl)
        
    On Error GoTo mError
    Do While mQuery <> ""
        If InStr(mQuery, "^") <> 0 Then
            mStr = Mid(mQuery, 1, InStr(mQuery, "^") - 1)
            mQuery = Mid(mQuery, InStr(mQuery, "^") + 1, Len(mQuery))
        Else
            mStr = Mid(mQuery, 1, Len(mQuery))
            mQuery = ""
        End If
        If mStr <> "" Then CnnDatabase.Execute mStr
    Loop
    
mError:

End Function

Public Function GetTouchValue() As String
    Dim mTouch As String
    mTouch = FindValue("select convert(varchar(10),getdate(),102) + convert(varchar(5),getdate(),108)")
    mTouch = Replace(mTouch, ".", "")
    mTouch = Replace(mTouch, ":", "")
    GetTouchValue = mTouch
End Function
    
Public Function ComboDataSelect(mCmb As ComboBox, mStr As String)
    Dim i As Integer
    For i = 0 To mCmb.ListCount - 1
        mCmb.ListIndex = i
        If mCmb.Text = mStr Then Exit For
    Next
End Function

Public Function PAD(mStr As String, mLength As Integer, mReplaceWith As String, Optional mRight As Boolean = True) As String
    If Len(Trim(mStr)) < mLength Then
        If mRight = True Then
            PAD = Replace(Space(mLength - Len(Trim(mStr))) + mStr, " ", mReplaceWith)
        Else
            PAD = Replace(mStr + Space(mLength - Len(Trim(mStr))), " ", mReplaceWith)
        End If
    End If
End Function

Public Function CheckPeriodLock(mtype As String, mDocDate As String) As Boolean
    CheckPeriodLock = False
    Dim mStr As String
    mStr = FindValue("Select IsNull(Locked,0) From PeriodLock where Yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and lockdate='" + Format(mDocDate, "dd-mmm-yyyy") + "' And Type='" + mtype + "'")
    If mStr = "1" Or mStr = "True" Then
        CheckPeriodLock = True
        MsgBox "Dear " + gUser + ", Select date's period is lock. Can't Accept", vbCritical + vbInformation
    End If
End Function

Public Function MMddYY(mDate As String) As String
    MMddYY = Format(mDate, "dd-mmm-yyyy")
End Function

Public Function GetToStoreCode(mtype As String) As String
    If Dir(App.Path + "\TfatGTToStore.Inf") = "" Then Exit Function
    
    Dim mArr() As String, mToStore As String
    'TfatGTToStore.Inf wrte --> Type^000023~000024~100002%Type2^100020~100021~%
    GetToStoreCode = ""
    mToStore = ReadFile(App.Path + "\TfatGTToStore.Inf", "")
    If InStr(mToStore, gType) <> 0 Then
        mToStore = Mid(mToStore, InStr(mToStore, mtype + "^") + 4)
        mToStore = Mid(mToStore, 1, InStr(mToStore, "%") - 1)
        mArr = Split(mToStore, "~")
        Dim i As Integer
        For i = 0 To UBound(mArr())
            GetToStoreCode = GetToStoreCode + "'" + mArr(i) + "',"
        Next
    End If
    If GetToStoreCode <> "" Then GetToStoreCode = Mid(GetToStoreCode, 1, Len(GetToStoreCode) - 1)
End Function

Public Function TextBoxBlank(mForm As Form, Optional mtag As String = "")
    Dim NewControl As Variant
    For Each NewControl In mForm.Controls
        If TypeOf NewControl Is TextBox Then
            If NewControl.Tag = mtag Then
                NewControl.Text = ""
            End If
        End If
    Next
End Function

Public Sub RecordSetCopy(rsTarget As ADODB.Recordset, rsSource As ADODB.Recordset)
    Dim i As Integer, n As Integer
    For i = 0 To rsSource.Fields.Count - 1
        For n = 0 To rsTarget.Fields.Count - 1
            If UCase(rsTarget.Fields(n).Name) = UCase(rsSource.Fields(i).Name) Then
                rsTarget.Fields(n).Value = rsSource.Fields(i).Value
            End If
        Next
    Next
End Sub

Public Function BlankComboValidation(mCmb As ComboBox, mMsg As String) As Boolean
    BlankComboValidation = True
    If mCmb.ListIndex = -1 Then
        MsgBox gSal + " " + mMsg + " Not selected", vbOKOnly + vbInformation
        BlankComboValidation = False
    End If
End Function

Public Function BlankTextBoxValidation(mtext As TextBox, mMsg As String, Optional mNum As Boolean = False) As Boolean
    BlankTextBoxValidation = True
    If mNum = True Then
        If Val(mtext.Text) = 0 Then BlankTextBoxValidation = False
    Else
        If mtext.Text = "" Then BlankTextBoxValidation = False
    End If
    If BlankTextBoxValidation = False Then MsgBox gSal + " " + mMsg + " Not entered", vbOKOnly + vbInformation
End Function

Public Function BlankStringValidation(mStr As String, mMsg As String) As Boolean
    BlankStringValidation = True
    If mStr = "" Then
        MsgBox gSal + " " + mMsg + " Not selected", vbOKOnly + vbInformation
        BlankStringValidation = False
    End If
End Function

Public Function GetStockQty2(mCode As String, mStoreName As String, mStoreCode As String, Optional mAllocStr As String = "", Optional mWONumber As String = "") As Double
    If mCode = "" Then Exit Function
    If mStoreCode = "" Then mStoreCode = FindValue("Select IsNull(Code,'') from Stores where Name='" + mStoreName + "' and Branch='" + gBranch + "'")
    If Trim(mAllocStr) <> "" Then
        If Mid(UCase(Trim(mAllocStr)), 1, 3) <> "AND" Then mAllocStr = " And " + mAllocStr
    End If
    Dim mdec As Integer
    mdec = Val(FindValue("Select IsNull(NoofDecimal,0) from UnitMaster where ShortName=(Select Top 1 IsNull(Unit,'') From ItemMaster where Code='" + mCode + "')"))
    GetStockQty2 = FindValue("Select IsNull(sum(Qty2)," + CStr(mdec) + ") from stock where Code='" + mCode + "' and Store='" + mStoreCode + "' And Left(Authorise,1)='A' And NotInStock=0  " + mAllocStr)
    If Trim(mWONumber) <> "" Then
        GetStockQty2 = GetStockQty2 + FindValue("Select IsNull(sum(Qty2)," + CStr(mdec) + ") from stockReserve where Code='" + mCode + "' and CloseFlag=0 And CancFlag=0 and YearCode='" + Left(mWONumber, 11) + "' And Branch='" + gBranch + "' and Type='" + Mid(mWONumber, 12, 3) + "' and Prefix='" + Mid(mWONumber, 15, 8) + "' and Srl='" + Mid(mWONumber, 23) + "' " + mAllocStr)
    End If
End Function

Public Function GetSnoIncrease(mSno As String, mLength As Integer, Optional mtable As String = "", Optional mField As String = "", Optional mCond As String = "", Optional mSkipLengthFill As Boolean = False)
    If mtable = "" Then
        mSno = CStr(Val(mSno) + 1)
    Else
        mSno = CStr(Val(FindData(mtable, "IsNull(Max(Cast(" + mField + " as int)),0)", mCond)) + 1)
    End If
    If Len(mSno) < mLength And mSkipLengthFill = False Then
        mSno = Replace(Space(mLength - Len(mSno)), " ", "0") + mSno
    End If
    GetSnoIncrease = mSno
End Function
Public Function FindData(mtable As String, mField As String, Optional mCond As String = "", Optional mdatatype As String = "T", Optional msqlstr As String = "", Optional mTSGeneral As Boolean = False)
    On Error GoTo mError
    If mdatatype = "N" Then
        mField = "IsNull(" + mField + ",0)"
    Else
        mField = "IsNull(" + mField + ",'')"
    End If
    
    If mTSGeneral = True Then mtable = "TSGeneral.Dbo." + mtable
    
    Dim rsFind As New ADODB.Recordset
    rsFind.CursorLocation = adUseClient
    rsFind.Open IIf(msqlstr <> "", msqlstr, "Select " + mField + " From " + mtable + IIf(mCond <> "", " Where " + mCond, "")), CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsFind.RecordCount > 0 Then
        FindData = rsFind.Fields(0)
    End If
    rsFind.Close
mError:
    If Err.Number <> 0 Then MsgBox Err.Description
End Function

Public Function FindSnoNew(ByVal mSno As String)
    
End Function

Public Function GetIndType(mtype As String) As String
    If Dir(App.Path + "\TfatIndentPickUp.Inf") = "" Then Exit Function
    
    Dim mArr() As String, mIType As String
    'TfatGTToStore.Inf wrte --> Type^000023~000024~100002%Type2^100020~100021~%
    GetIndType = ""
    mIType = ReadFile(App.Path + "\TfatIndentPickUp.Inf", "")
    If InStr(mIType, gType) <> 0 Then
        mIType = Mid(mIType, InStr(mIType, mtype + "^") + 4)
        mIType = Mid(mIType, 1, InStr(mIType, "%") - 1)
        mArr = Split(mIType, "~")
        Dim i As Integer
        For i = 0 To UBound(mArr())
            GetIndType = GetIndType + "'" + mArr(i) + "',"
        Next
    End If
    If GetIndType <> "" Then GetIndType = Mid(GetIndType, 1, Len(GetIndType) - 1)
End Function

Public Function GetSalesType(mtype As String) As String
    If Dir(App.Path + "\TfatChallan.Inf") = "" Then Exit Function
    
    Dim mArr() As String, mToStore As String
    'TfatGTToStore.Inf wrte --> Type^000023~000024~100002%Type2^100020~100021~%
    GetSalesType = ""
    mToStore = ReadFile(App.Path + "\TfatChallan.Inf", "")
    If InStr(mToStore, gType) <> 0 Then
        mToStore = Mid(mToStore, InStr(mToStore, mtype + "^") + 4)
        mToStore = Mid(mToStore, 1, InStr(mToStore, "%") - 1)
        mArr = Split(mToStore, "~")
        Dim i As Integer
        For i = 0 To UBound(mArr())
            If mArr(i) <> "" Then GetSalesType = GetSalesType + "'" + mArr(i) + "',"
        Next
    End If
    If GetSalesType <> "" Then GetSalesType = Mid(GetSalesType, 1, Len(GetSalesType) - 1)
End Function
Public Function GetYearCode(mDt As String)
    Dim mDate As String
    mDate = mDt
    GetYearCode = ""
    Dim mYear As String
    If mDate <> "" Then
        mYear = Trim(CStr(Year(mDate)))
        If Month(mDate) >= 1 And Month(mDate) <= 3 Then
            mYear = Trim(CStr(Val(mYear) - 1))
        End If
        GetYearCode = "0010104" + mYear
    End If
    If GetYearCode = "" Then
        mDate = Now
        mYear = Trim(CStr(Year(mDate)))
        If Month(mDate) >= 1 And Month(mDate) <= 3 Then
            mYear = Trim(CStr(Val(mYear) - 1))
        End If
        GetYearCode = "0010104" + mYear
    End If
End Function
Public Function GetYearCodeOld(mDt As String)
    Dim mDate As String
    mDate = mDt
    GetYearCodeOld = ""
    Dim mYear As String
    If mDate <> "" Then
        mYear = Trim(CStr(Year(mDate)))
        If Month(mDate) >= 1 And Month(mDate) <= 3 Then
            mYear = Trim(CStr(Val(mYear) - 1))
        End If
        GetYearCodeOld = "0010104" + CStr(Val(mYear - 1))
    End If
    If GetYearCodeOld = "" Then
        mDate = Now
        mYear = Trim(CStr(Year(mDate)))
        If Month(mDate) >= 1 And Month(mDate) <= 3 Then
            mYear = Trim(CStr(Val(mYear - 1) - 1))
        End If
        GetYearCodeOld = "0010104" + CStr(Val(mYear - 1))
    End If
End Function

Public Function ReadFile1(ByVal xFile As String) As String
    If Dir(xFile, vbHidden) = "" Then Exit Function
    ReadFile1 = ""
    Dim MyChar
    MyChar = ""
    'On Error GoTo mfilenotfound
    Open xFile For Input As #1  ' Open file.
    Do While Not EOF(1)   ' Loop until end of file.
       MyChar = Input(1, #1)   ' Get one character.
       ReadFile1 = ReadFile1 + MyChar
    Loop
    Close #1   ' Close file.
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
       Else
          keyvalue = 0
       End If
    End If
End Function

Public Function DatePeriodCheck(mDate As String) As Boolean
'    DatePeriodCheck = True
'    Dim mStDate As String, mEdDate As String
'
'    mStDate = "01-" + Left(MonthName(Val(Mid(gYearCode, 3, 2))), 3) + "-20" + Left(gYearCode, 2)
'    mEdDate = "31-" + Left(MonthName(Val(Mid(gYearCode, 7, 2))), 3) + "-20" + Mid(gYearCode, 5, 2)
'
'    If DateValue(mDate) < DateValue(mStDate) Or DateValue(mDate) > DateValue(mEdDate) Then
'        MsgBox gSal + " Date must be in financial account period", vbOKOnly + vbInformation
'        Exit Function
'    End If
'
'    DatePeriodCheck = True
    DatePeriodCheck = False
    Dim mStr As String
    mStr = FindValue("Select IsNull(Locked,0) From PeriodLock where Yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and lockdate='" + Format(mDate, "dd-mmm-yyyy") + "' And Type='" + gType + "'")
    If mStr = "1" Or mStr = "True" Then
        DatePeriodCheck = True
        'MsgBox "Dear " + gUser + ", Select date's period is lock. Can't Accept", vbCritical + vbInformation
    End If
End Function
Public Function PAD1(mStr As String, mLength As Integer, Optional mReplaceWith As String = "0", Optional mRight As Boolean = True) As String
    PAD1 = mStr
    If Len(Trim(mStr)) < mLength Then
        If mRight = True Then
            PAD1 = Replace(Space(mLength - Len(Trim(mStr))) + mStr, " ", mReplaceWith)
        Else
            PAD1 = Replace(mStr + Space(mLength - Len(Trim(mStr))), " ", mReplaceWith)
        End If
    End If
End Function


