Attribute VB_Name = "MainModule"
Option Explicit
    Public cnnDataBase As New ADODB.Connection
    Public cnnGeneral As New ADODB.Connection
    Public gUser As String, gSal As String
    Public gBranch As String, gYearCode As String, gBranchName As String
    Public gHWSerial As String
    Public gDataBase As String, gDataBaseGen As String, gDataBaseGenStr As String
    Public gActiveDate As String
    Public gCurrName As String
    Public gTokenNumber As Integer
    Public gSQLServer As String
    Public mOAtype As String
    Public gPurchVatApp As Boolean, gPurchProdVatApp As Boolean
    Public gSalesVatApp As Boolean, gSalesProdVatApp As Boolean
    Public gFirstUseofSoftWare As Boolean
    Public xLib As New TfatStdLib
    
    '********* Control Para
    Public gsQtyDec As Integer
    Public mFileSno As Integer
    Public gCurrDec As Integer
    Public gdtStartDate As Date
    Public gdtLastDate As Date
    
    Public gVer As String
    
    'For T.fat TfatSetRT.MDB, in T.fat menu item store in TfatSetRT<TfatMenu>.MDB
    'Store gMenuArr(n,0) as TfatMenuID  & gMe nMenuArr(n,1) as our menu ID
    Public gMenuArr(100, 2) As String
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

   
Public Sub Main()
    gFirstUseofSoftWare = False

    '''FrmSplash.Show vbModal  'jjj
    
    Dim Cnn As New ADODB.Connection
    Cnn.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    Dim rsmain As New ADODB.Recordset
    
    'Attach Data base from App.path\Data folder
    If gFirstUseofSoftWare = True Then
        If Dir(App.Path + "\Data\Restaurant001.Mdf") = "" Then
            MsgBox "Restaurant.Mdf file not found in Data Folder", vbOKOnly + vbInformation
            Exit Sub
        End If
    
        If Dir(App.Path + "\Data\nRestaurant.Mdf") = "" Then
            MsgBox "nRestaurant.Mdf file not found in Data Folder", vbOKOnly + vbInformation
            Exit Sub
        End If
        
        Dim mServer As String
        mServer = "(Local)"
        
        'mServer = InputBox("Dear User, Please Enter SQL Sever Name", "T.fat Restaurant Data Attachment")
        If mServer <> "" Then
            Dim CnnData As New ADODB.Connection
            CnnData.Open "Provider=SQLOLEDB.1;User Id=sa;Password=;server=" + mServer + ";"
            CnnData.BeginTrans
            CnnData.Execute "EXEC sp_attach_db @dbname = N'Restaurant001'," _
                & "@filename1 = N'" + App.Path + "\Data\Restaurant001.mdf'," _
                & "@filename2 = N'" + App.Path + "\Data\Restaurant001_log.ldf'"

            CnnData.Execute "EXEC sp_attach_db @dbname = N'nRestaurant'," _
                & "@filename1 = N'" + App.Path + "\Data\nRestaurant.mdf'," _
                & "@filename2 = N'" + App.Path + "\Data\nRestaurant.ldf'"
                
            CnnData.CommitTrans
            
            Cnn.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
            rsmain.CursorLocation = adUseClient
            rsmain.Open "select * from sqlserver", Cnn, adOpenKeyset, adLockPessimistic, adCmdText
            If rsmain.EOF = False Then
                rsmain!FirstTimeUser = "YES"
                rsmain!ServerName = mServer
                
                rsmain.Update
            End If
            rsmain.Close
            Cnn.Close
        Else
            MsgBox "SQL Server name not entered proper", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
            Dim md As Date, md1 As Date
            rsmain.Open "select * from sqlserver", Cnn, adOpenKeyset, adLockPessimistic, adCmdText
            If rsmain.EOF = False Then
                md = rsmain!yearEddate
            End If
            rsmain.Close
             
     
    gVer = "E"
 
      '  md = ReadFile(App.Path + "\Tfat.Inf")
        
      
'        md1 = Format(md, "DD/MM/YYYY")
'        If CStr(md) <> "" Then
'            md = DateAdd("d", 7, Format(md, "dd-MMM-yyyy"))
'        End If
'        If CStr(md) = "" Then
'            Unload FrmMain
'        End If
'        Dim mCurr As Date
'        mCurr = Format(Now, "DD-MMM-YYYY")
'        If mCurr > md Then
'            Unload FrmMain
'        Else
'            FrmMain.StatusBar.Panels(2).Text = "YOUR TRIAL PERIOD IS EXPIRE ON : " + CStr(md1)
'            FrmMain.Show
'        End If
    'FrmMain.Show
    FrmPassWord.Show
End Sub

Public Function FindValue(ByVal msqlstr As String)
    Dim rs As New ADODB.Recordset
    FindValue = ""
    rs.CursorLocation = adUseClient
    rs.Open msqlstr, cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
    If rs.EOF = False Then
        FindValue = rs.Fields(0)
    End If
    rs.Close
End Function

Public Function GetSnoIncrease(mSno As String, mlength As Integer, Optional mTable As String = "", Optional mField As String = "", Optional mCond As String = "")
    If mTable = "" Then
        mSno = CStr(Val(mSno) + 1)
    Else
        mSno = CStr(Val(FindData(mTable, "IsNull(Max(" + mField + "),0)", mCond)) + 1)
    End If
    If Len(mSno) < mlength Then
        mSno = Replace(Space(mlength - Len(mSno)), " ", "0") + mSno
    End If
    GetSnoIncrease = mSno
End Function

Public Function CenterMe(mForm As Form)
    Dim mHeight As Integer, mWidth As Integer
    mHeight = FrmMain.StatusBar.Top
    mWidth = FrmMain.Width
    mForm.Top = ((mHeight - mForm.Height) / 2)
    mForm.Left = ((mWidth - mForm.Width) / 2)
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

Public Function FindData(mTable As String, mField As String, Optional mCond As String = "", Optional mDataType As String = "T", Optional msqlstr As String = "", Optional mTSGeneral As Boolean = False)
    If mDataType = "N" Then
        mField = "IsNull(" + mField + ",0)"
    Else
        mField = "IsNull(" + mField + ",'')"
    End If
    
    If mTSGeneral = True Then mTable = "TSGeneral.Dbo." + mTable
    
    Dim rsFind As New ADODB.Recordset
    rsFind.CursorLocation = adUseClient
    rsFind.Open IIf(msqlstr <> "", msqlstr, "Select " + mField + " from " + mTable + IIf(mCond <> "", " Where " + mCond, "")), cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
    If rsFind.RecordCount > 0 Then
        FindData = rsFind.Fields(0)
    End If
    rsFind.Close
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

Public Function OpenRsAdd(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), cnnDataBase, adOpenKeyset, adLockPessimistic, adCmdText
End Function

Public Function OpenRsView(ByVal xDb As ADODB.Recordset, Optional ByVal mDataBase As String = "", Optional ByVal mCond As String = "", Optional ByVal mField As String = "", Optional ByVal msqlstr As String = "", Optional ByVal mOrder As String = "", Optional ByVal mGroup As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(Trim(msqlstr) <> "", msqlstr, "Select " + IIf(Trim(mField) <> "", mField, "*") + " From " + mDataBase + IIf(mCond <> "", " Where " + mCond, " ") + IIf(mGroup <> "", " Group By " + mGroup, " ") + IIf(mOrder <> "", " Order By " + mOrder, " ")), cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
End Function

Public Function DropTable(xTable As String)
    cnnDataBase.Execute "drop table " + xTable
End Function

Public Function DeleteData(xTable As String, Optional xWhere As String)
    cnnDataBase.Execute "Delete from " + xTable + IIf(Trim(xWhere) <> "", " Where " + xWhere, "")
End Function

Public Function ComboAdd(cmbData As ComboBox, msqlstr As String, Optional mItemDataField As String = "")
    cmbData.Clear
    Dim rscnn As New ADODB.Recordset, i As Integer
    rscnn.CursorLocation = adUseClient
    rscnn.Open msqlstr, cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
    If rscnn.RecordCount > 0 Then
        i = 0
        rscnn.MoveFirst
        Do Until rscnn.EOF
            cmbData.AddItem rscnn.Fields(0), i
            If mItemDataField <> "" Then
                cmbData.ItemData(i) = Val(rscnn.Fields(mItemDataField))
            End If
            i = i + 1
            rscnn.MoveNext
        Loop
    End If
    rscnn.Close
End Function

Public Function ListAdd(lstbox As ListBox, msqlstr As String)
    lstbox.Clear
    Dim rscnn As New ADODB.Recordset
    rscnn.CursorLocation = adUseClient
    rscnn.Open msqlstr, cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
    Dim i As Integer
    i = 1
    If rscnn.RecordCount > 0 Then
        rscnn.MoveFirst
        Do Until rscnn.EOF
            lstbox.AddItem rscnn.Fields(0)
            If InStr(1, mOAtype, rscnn.Fields(0)) <> 0 Then
                lstbox.Selected(i - 1) = True
            End If
            i = i + 1
            rscnn.MoveNext
        Loop
    End If
    rscnn.Close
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
        
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL" Then xdatabase.Fields(i).Value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL2" Then xdatabase.Fields(i).Value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "AUTHIDS" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "AUTHORISE" Then xdatabase.Fields(i).Value = "A00"
        If UCase(xdatabase.Fields(i).Name) = "ENTEREDBY" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "BRANCH" Then xdatabase.Fields(i).Value = gBranch
        If UCase(xdatabase.Fields(i).Name) = "TOUCHVALUE" Then xdatabase.Fields(i).Value = TouchValueGet
    Next
End Function

Public Function FormSetup(mForm As Form, Optional mNotChangeForm As Boolean = True, Optional mWidthChange As Boolean = True)
    Dim mHeight As Integer, mWidth As Integer, mFrame As Boolean
    mHeight = FrmMain.StatusBar.Top
    mWidth = FrmMain.Width
    On Error Resume Next
    Dim mDiff As Integer
    
    If mNotChangeForm <> False Then
        With mForm
            If .Height < mHeight Then
                .Height = mHeight - 750
                'If mWidthChange = True Then .Width = mWidth - 750
                .ImageBar.Width = mForm.Width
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
    
    mForm.Top = 0
    mForm.Left = ((mWidth - mForm.Width) / 2)
End Function

Public Function ComboDataSelect(mCombo As ComboBox, mStr As String)
    Dim i As Integer, mFind  As Boolean
    mFind = False
    For i = 0 To mCombo.ListCount - 1
        mCombo.ListIndex = i
        If mCombo.Text = mStr Then
            mFind = True
            Exit For
        End If
    Next
    If mFind = False Then mCombo.ListIndex = -1
End Function

Public Function TouchValueGet() As Currency
    Dim mStr As String
    TouchValueGet = Val(Format(FindValue("Select getdate()"), "YYYYMMDDHHMM"))
End Function

Public Function TempFileCreate(ByVal xBaseTable As String, xSqlstr As String)
    TempFileCreate = ""
    Dim rs As New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "select max(name) as name from sysobjects where name like '%TempOth%'", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
    If rs.EOF = False Then
       TempFileCreate = Mid(rs.Fields("name"), 8, Len(rs.Fields("name")) - 1)
    End If
    rs.Close
    If TempFileCreate <> "" Then
        TempFileCreate = "TempOth" + Trim(Str(Val(TempFileCreate) + 1))
    Else
        TempFileCreate = "TempOth10001"
    End If
    rs.CursorLocation = adUseClient
    If TempFileCreate <> "" Then
        If xSqlstr = "" Then
            rs.Open "select * into " + TempFileCreate + " from " + xBaseTable + " where 1=2", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
        Else
            rs.Open "select * into " + TempFileCreate + " from " + xBaseTable + " where " + xSqlstr, cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
        End If
    End If
End Function

Public Function GridLineColor(mGrid As MSHFlexGrid)
    If mGrid.Rows <= 2 Then Exit Function
    Dim i As Integer, mno As Currency, n As Integer, mWhite As Boolean
    For i = mGrid.FixedRows To mGrid.Rows - 1
        mGrid.Row = i
        If InStr(Str(i / 2), ".") <> 0 Then
            mWhite = True
        Else
            mWhite = False
        End If
        
        For n = 0 To mGrid.Cols - 1
            mGrid.Col = n
            If mWhite Then
                mGrid.CellBackColor = vbWhite
            Else
                mGrid.CellBackColor = 14540769#
            End If
        Next
    Next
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

Public Function GetYearCode(mDate As String)
    gYearCode = ""
    If mDate <> "" Then
        Dim myear As String
        myear = Trim(CStr(Year(mDate)))
        If Month(mDate) >= 1 And Month(mDate) <= 3 Then
            myear = Trim(CStr(Val(myear) - 1))
        End If
        GetYearCode = "0010104" + myear
    End If
End Function

Public Function SameFieldUpdate(rsSource As ADODB.Recordset, rsDest As ADODB.Recordset)
    

End Function

Public Function MMddYY(mDate As String)
    MMddYY = Format(mDate, "dd-mmm-yyyy")
End Function

Public Function NightAuditProcess() As Boolean
    NightAuditProcess = False
    
    If gActiveDate = "" Then
        MsgBox gSal + "Night Audit already done", vbOKOnly + vbInformation
        Exit Function
    End If
    
    If FindData("openTables", "TableCode", "Ltrim(Rtrim(TableCode))<>''") <> "" Then
        MsgBox gSal + " Pending Kot found", vbOKOnly + vbInformation
        Exit Function
    End If
    
    Dim rsSales As New ADODB.Recordset, n As Integer, mTouchValue As Currency
    Dim rsDoctype As New ADODB.Recordset, mType As String, mFCCode As String
    Dim mArrAmt() As Currency, mArrCode() As String, mBillAmt As Currency, mTipAmt As Currency
    Dim mCashCode As String, mChqCode As String, mSalesCode As String, mTipCode As String
    Dim mSrl As String, mSubType As String, mMainType As String, mTime As String
    
    cnnDataBase.BeginTrans
    
    mTouchValue = TouchValueGet
    mTime = Mid(Trim(CStr(mTouchValue)), 9, 2) + ":" + Mid(Trim(CStr(mTouchValue)), 11, 2)
    
    cnnDataBase.Execute "Update WorkingInfo set Closed=1,CloseTime='" + mTime + "',ClosedBy='" + gUser + "' where WorkDate='" + MMddYY(gActiveDate) + "'"
    Dim rsWork As New ADODB.Recordset
    OpenRsAdd rsWork, "WorkingInfo"
    With rsWork
        .AddNew
        !Closed = 0
        !ClosedBy = ""
        !CloseTime = ""
        !WorkDate = MMddYY(DateAdd("d", 1, gActiveDate))
        !opened = 0
        !openedBy = ""
        !openTime = ""
        !TouchValue = mTouchValue
        !Authorise = "A00"
        !AuthIDs = gUser
        !HWSerial = gHWSerial
        !HWSerial2 = gHWSerial
        !EnteredBy = gUser
        !TokenNumber = Val(FindValue("Select IsNull(TokenNumber,0) From WorkingInfo where WorkDate='" + MMddYY(DateAdd("d", -1, MMddYY(gActiveDate))) + "'"))
        .Update
    End With
    
    ReDim mArrAmt(0)
    ReDim mArrCode(0)
    
    OpenRsView rsSales, "rSales", "DocDate='" + MMddYY(gActiveDate) + "' and Posted=0 and Canceled=0", "Amt1,Amt2,Amt3,Bearer,BillAmount,Branch,Captain,CashAmt,CCAmt,ChqAmt,ChqNo,Code,Coupon,CVAmt,DebitAmt,Debtors,Disc,DiscAmt,FCAmt1,FCAmt2,FCAmt3,Name,NetAmount,Roundoff,TipsAmt,Val1,Val2,Val3,CardAmt,CardNumber,TaxAmt,AddTaxAmt,Type,CCBank,FCType1,FCType2,FCType3"
    If rsSales.EOF = False Then
        rsSales.MoveFirst
        Do While rsSales.EOF = False
            mType = rsSales!Type
            
            DeleteData "Sales", "Type='" + mType + "' and DocDate='" + MMddYY(gActiveDate) + "' and Branch='" + gBranch + "'"
            DeleteData "Stock", "Type='" + mType + "' and DocDate='" + MMddYY(gActiveDate) + "' and Branch='" + gBranch + "'"
            DeleteData "Ledger", "Type='" + mType + "' and DocDate='" + MMddYY(gActiveDate) + "' and Branch='" + gBranch + "'"
            
            mBillAmt = mBillAmt + rsSales!BillAmount
            OpenRsView rsDoctype, "DocTypes", "Branch='" + gBranch + "' and Code='" + rsSales!Type + "'", "CashCode,TipCode,ChqCode,SalesCode"
            If rsDoctype.EOF = False Then
                mCashCode = rsDoctype!CashCode
                mChqCode = rsDoctype!ChqCode
                mSalesCode = rsDoctype!SalesCode
                mTipCode = rsDoctype!TipCode
            End If
            rsDoctype.Close
            
            'Cash Amount Posting
            If rsSales!CashAmt <> 0 Then
                If mCashCode = "" Then
                    MsgBox gSal + "Cash Account Posting Code not found in Tr.Type" + rsSales!Type, vbOKOnly + vbCritical
                    rsSales.Close
                    cnnDataBase.RollbackTrans
                    Exit Function
                End If
                n = mFindInArr(mArrCode, mCashCode)
                If n <> -1 Then
                    mArrAmt(n) = mArrAmt(n) + rsSales!CashAmt
                Else
                    ReDim Preserve mArrAmt(UBound(mArrAmt) + 1)
                    ReDim Preserve mArrCode(UBound(mArrCode) + 1)
                    n = UBound(mArrCode)
                    mArrCode(n) = mCashCode
                    mArrAmt(n) = rsSales!CashAmt
                End If
            End If
            
            'Cheque Bank Amount Posting
            If rsSales!ChqAmt <> 0 Then
                If mChqCode = "" Then
                    MsgBox gSal + "Cheque's Bank Account Posting Code not found in Tr.Type" + rsSales!Type, vbOKOnly + vbCritical
                    rsSales.Close
                    cnnDataBase.RollbackTrans
                    Exit Function
                End If
                n = mFindInArr(mArrCode, mChqCode)
                If n <> -1 Then
                    mArrAmt(n) = mArrAmt(n) + rsSales!ChqAmt
                Else
                    ReDim Preserve mArrAmt(UBound(mArrAmt) + 1)
                    ReDim Preserve mArrCode(UBound(mArrCode) + 1)
                    n = UBound(mArrCode)
                    mArrCode(n) = mChqCode
                    mArrAmt(n) = rsSales!ChqAmt
                End If
            End If
            
            'Credit Card Amount Posting
            If rsSales!CCAmt <> 0 Then
                If rsSales!CCBank = "" Then
                    MsgBox gSal + "Credit Card Account Posting Code not found in Tr.Type" + rsSales!Type, vbOKOnly + vbCritical
                    rsSales.Close
                    cnnDataBase.RollbackTrans
                    Exit Function
                End If
                n = mFindInArr(mArrCode, rsSales!CCBank)
                If n <> -1 Then
                    mArrAmt(n) = mArrAmt(n) + rsSales!CCBank
                Else
                    ReDim Preserve mArrAmt(UBound(mArrAmt) + 1)
                    ReDim Preserve mArrCode(UBound(mArrCode) + 1)
                    n = UBound(mArrCode)
                    mArrCode(n) = rsSales!CCBank
                    mArrAmt(n) = rsSales!CCAmt
                End If
            End If
            
            'Debit Amount Posting
            If rsSales!DebitAmt <> 0 Then
                If rsSales!Debtors = "" Then
                    MsgBox gSal + "Debtors Account Posting Code not found in Tr.Type" + rsSales!Type, vbOKOnly + vbCritical
                    rsSales.Close
                    cnnDataBase.RollbackTrans
                    Exit Function
                End If
                n = mFindInArr(mArrCode, rsSales!Debtors)
                If n <> -1 Then
                    mArrAmt(n) = mArrAmt(n) + rsSales!DebitAmt
                Else
                    ReDim Preserve mArrAmt(UBound(mArrAmt) + 1)
                    ReDim Preserve mArrCode(UBound(mArrCode) + 1)
                    n = UBound(mArrCode)
                    mArrCode(n) = rsSales!Debtors
                    mArrAmt(n) = rsSales!DebitAmt
                End If
            End If
            
            'Food Coupon 1
            If rsSales!FCAmt1 <> 0 Then
                If rsSales!FCType1 = "" Then
                    MsgBox gSal + "Food Coupan Type 1 is not selected", vbOKOnly + vbInformation
                    rsSales.Close
                    cnnDataBase.RollbackTrans
                    Exit Function
                End If
                
                mFCCode = FindData("FoodCoupons", "IsNull(PostCode,'')", "Code='" + rsSales!FCType1 + "'")
                If mFCCode = "" Then
                    MsgBox gSal + "Food Coupan 1 a/c. is not selected", vbOKOnly + vbInformation
                    rsSales.Close
                    cnnDataBase.RollbackTrans
                    Exit Function
                End If
                
                n = mFindInArr(mArrCode, mFCCode)
                If n <> -1 Then
                    mArrAmt(n) = mArrAmt(n) + rsSales!FCAmt1
                Else
                    ReDim Preserve mArrAmt(UBound(mArrAmt) + 1)
                    ReDim Preserve mArrCode(UBound(mArrCode) + 1)
                    n = UBound(mArrCode)
                    mArrCode(n) = mFCCode
                    mArrAmt(n) = rsSales!FCAmt1
                End If
            End If
            
            'Food Coupon 2
            If rsSales!FCAmt2 <> 0 Then
                If rsSales!FCType2 = "" Then
                    MsgBox gSal + "Food Coupan Type 2 is not selected", vbOKOnly + vbInformation
                    rsSales.Close
                    cnnDataBase.RollbackTrans
                    Exit Function
                End If
                
                mFCCode = FindData("FoodCoupons", "IsNull(PostCode,'')", "Code='" + rsSales!FCType2 + "'")
                If mFCCode = "" Then
                    MsgBox gSal + "Food Coupan 2 a/c. is not selected", vbOKOnly + vbInformation
                    rsSales.Close
                    cnnDataBase.RollbackTrans
                    Exit Function
                End If
                
                n = mFindInArr(mArrCode, mFCCode)
                If n <> -1 Then
                    mArrAmt(n) = mArrAmt(n) + rsSales!FCAmt2
                Else
                    ReDim Preserve mArrAmt(UBound(mArrAmt) + 1)
                    ReDim Preserve mArrCode(UBound(mArrCode) + 1)
                    n = UBound(mArrCode)
                    mArrCode(n) = mFCCode
                    mArrAmt(n) = rsSales!FCAmt2
                End If
            End If
            
            'Food Coupon 3
            If rsSales!FCAmt3 <> 0 Then
                If rsSales!FCType3 = "" Then
                    MsgBox gSal + "Food Coupan Type 3 is not selected", vbOKOnly + vbInformation
                    rsSales.Close
                    cnnDataBase.RollbackTrans
                    Exit Function
                End If
                
                mFCCode = FindData("FoodCoupons", "IsNull(PostCode,'')", "Code='" + rsSales!FCType3 + "'")
                If mFCCode = "" Then
                    MsgBox gSal + "Food Coupan 3 a/c. is not selected", vbOKOnly + vbInformation
                    rsSales.Close
                    cnnDataBase.RollbackTrans
                    Exit Function
                End If
                
                n = mFindInArr(mArrCode, mFCCode)
                If n <> -1 Then
                    mArrAmt(n) = mArrAmt(n) + rsSales!FCAmt3
                Else
                    ReDim Preserve mArrAmt(UBound(mArrAmt) + 1)
                    ReDim Preserve mArrCode(UBound(mArrCode) + 1)
                    n = UBound(mArrCode)
                    mArrCode(n) = mFCCode
                    mArrAmt(n) = rsSales!FCAmt3
                End If
            End If
            
            
            mTipAmt = mTipAmt + rsSales!TipsAmt
            rsSales.MoveNext
        Loop
    End If
    rsSales.Close
    
    If mTipAmt <> 0 And mTipCode = "" Then
        MsgBox gSal + " Tip A/c. Code not found. Can't Process.", vbOKOnly + vbInformation
        cnnDataBase.RollbackTrans
        Exit Function
    End If
    
    If mBillAmt = 0 Then
        cnnDataBase.Execute "Update rStock set NotinStock=1,TouchValue=" + CStr(mTouchValue) + " where DocDate='" + MMddYY(gActiveDate) + "' And Left(BillNo,3)='" + mType + "'"
        cnnDataBase.Execute "Update rSales set Posted=0,TouchValue=" + CStr(mTouchValue) + " where DocDate='" + MMddYY(gActiveDate) + "' And Left(BillNo,3)='" + mType + "'"
        cnnDataBase.CommitTrans
        NightAuditProcess = True
        cnnDataBase.RollbackTrans
        Exit Function
    Else
        'DocType Fetch
        OpenRsView rsSales, "DocTypes", "Code='" + mType + "' and Branch='" + gBranch + "'", "SubType,MainType"
        If rsSales.EOF = False Then
            mSubType = rsSales!SubType
            mMainType = rsSales!Maintype
        End If
        rsSales.Close
        
        mSrl = GetSnoIncrease("", 6, "Sales", "Srl", "Type='" + mType + "' and Branch='" + gBranch + "' and YearCode='" + gYearCode + "'")
        
        'Sales Table Posting
        OpenRsAdd rsSales, "Sales"
        With rsSales
            .AddNew
            NullValueCheck rsSales
            !YearCode = gYearCode
            !Branch = gBranch
            !Type = mType
            !Prefix = Space(8)
            !Srl = mSrl
            !Code = mSalesCode
            !Amt = mBillAmt
            !Amt1 = mBillAmt
            !Val1 = mBillAmt
            !DocDate = MMddYY(gActiveDate)
            !Salesman = "100000"
            !TouchValue = mTouchValue
            !EnteredBy = gUser
            !Authorise = "A00"
            !AuthIDs = gUser
            !HWSerial = gHWSerial
            !HWSerial2 = gHWSerial
            .Update
        End With
        rsSales.Close
        
        'Stock Table Update
        Dim rsStk As New ADODB.Recordset, mSno As String
        rsSales.CursorLocation = adUseClient
        rsSales.Open "Select Store,Code,TaxCode,sum(Amt) as Amt,sum(Qty) as Qty,sum(TaxAmt) as TaxAmt from rStock where Branch='" + gBranch + "' and DocDate='" + MMddYY(gActiveDate) + "' and Left(BillNo,3)='" + mType + "' Group by Store,Code,TaxCode", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
        If rsSales.EOF = False Then
            rsSales.MoveFirst
            mSno = "00000"
            OpenRsAdd rsStk, "Stock"
            Do While rsSales.EOF = False
                mSno = GetSnoIncrease(mSno, 5)
                With rsStk
                    .AddNew
                    NullValueCheck rsStk
                    !YearCode = gYearCode
                    !Branch = gBranch
                    !Type = mType
                    !Prefix = Space(8)
                    !Srl = mSrl
                    !Sno = mSno
                    !DocDate = MMddYY(gActiveDate)
                    !Code = rsSales!Code
                    !Qty = rsSales!Qty
                    !Qty2 = rsSales!Qty
                    !Amt = rsSales!Amt
                    !TaxCode = rsSales!TaxCode
                    !Rate = Round(Abs(rsSales!Amt) / Abs(rsSales!Qty), 2)
                    !NotinStock = 0
                    !Store = rsSales!Store
                    !Unit = FindData("ItemMaster", "Unit", "Code='" + rsSales!Code + "'")
                    !PerUnit = !Unit
                    !CurrName = gCurrName
                    !CurrRate = 1
                    !Authorise = "A00"
                    !AuthIDs = gUser
                    !HWSerial = gHWSerial
                    !HWSerial2 = gHWSerial
                    !TouchValue = mTouchValue
                    .Update
                End With
                rsSales.MoveNext
            Loop
            rsStk.Close
        End If
        rsSales.Close
        
        'Ledger Posting Credit Account
        Dim rsLedger As New ADODB.Recordset
        OpenRsAdd rsLedger, "Ledger"
        mSno = "00000"
        'Ledger Posting Debit Account - Sales Account
        If mSalesCode <> "" Then
            With rsLedger
                .AddNew
                NullValueCheck rsLedger
                mSno = GetSnoIncrease(mSno, 5)
                !YearCode = gYearCode
                !Branch = gBranch
                !Type = mType
                !Prefix = Space(8)
                !Srl = mSrl
                !Sno = mSno
                !DocDate = MMddYY(gActiveDate)
                !Code = mSalesCode
                !Debit = mBillAmt
                !Credit = 0
                !EnteredBy = gUser
                !Authorise = "A00"
                !AuthIDs = gUser
                !HWSerial = gHWSerial
                !HWSerial2 = gHWSerial
                !TouchValue = mTouchValue
                .Update
            End With
        End If
    
        'Ledger Posting Debit Account - Tips Amt.
        If mTipCode <> "" And mTipAmt <> 0 Then
            With rsLedger
                .AddNew
                NullValueCheck rsLedger
                mSno = GetSnoIncrease(mSno, 5)
                !YearCode = gYearCode
                !Branch = gBranch
                !Type = mType
                !Prefix = Space(8)
                !Srl = mSrl
                !Sno = mSno
                !DocDate = MMddYY(gActiveDate)
                !Code = mTipCode
                !Debit = mTipAmt
                !Credit = 0
                !EnteredBy = gUser
                !Authorise = "A00"
                !AuthIDs = gUser
                !HWSerial = gHWSerial
                !HWSerial2 = gHWSerial
                !TouchValue = mTouchValue
                .Update
            End With
        End If
        
        For n = 0 To UBound(mArrCode)
            If mArrCode(n) <> "" And mArrAmt(n) <> 0 Then
                With rsLedger
                    .AddNew
                    NullValueCheck rsLedger
                    mSno = GetSnoIncrease(mSno, 5)
                    !YearCode = gYearCode
                    !Branch = gBranch
                    !Type = mType
                    !Prefix = Space(8)
                    !Srl = mSrl
                    !Sno = mSno
                    !DocDate = MMddYY(gActiveDate)
                    !Code = mArrCode(n)
                    !Debit = 0
                    !Credit = mArrAmt(n)
                    !AltCode = mSalesCode
                    !EnteredBy = gUser
                    !Authorise = "A00"
                    !AuthIDs = gUser
                    !HWSerial = gHWSerial
                    !HWSerial2 = gHWSerial
                    !TouchValue = mTouchValue
                    .Update
                End With
            End If
        Next
        rsLedger.Close
        
    End If
    
    cnnDataBase.Execute "Update rStock set NotinStock=1,TouchValue=" + CStr(mTouchValue) + " where DocDate='" + MMddYY(gActiveDate) + "' And Left(BillNo,3)='" + mType + "'"
    cnnDataBase.Execute "Update rSales set Posted=1,TouchValue=" + CStr(mTouchValue) + " where DocDate='" + MMddYY(gActiveDate) + "' And Type='" + mType + "'"
    
    cnnDataBase.CommitTrans
    gActiveDate = ""
    
    NightAuditProcess = True
End Function

Public Function mFindInArr(mArr() As String, mStr As String) As Currency
    Dim i As Integer, mFind As Boolean
    mFind = False
    mFindInArr = -1
    On Error GoTo mError
    For i = 0 To UBound(mArr)
        If mArr(i) = mStr Then
            mFindInArr = i
            mFind = True
            Exit For
        End If
    Next
    If mFind = False Then mFindInArr = -1
mError:
    mFindInArr = -1
End Function

Public Function ddmmyyyy(mDate As String)
    ddmmyyyy = Format(mDate, "dd/mm/yyyy")
End Function

Public Function ActiveDateFind() As Boolean
    If gActiveDate = "" Then
        ActiveDateFind = False
        MsgBox "Active Date Not Found", vbOKOnly + vbCritical
    Else
        ActiveDateFind = True
    End If
End Function

Public Function ActiveDateSet()
    gActiveDate = ""
    gActiveDate = FindValue("Select IsNull(WorkDate,'') From WorkingInfo Where opened=1 and Closed=0")
    If gActiveDate = "" And FindValue("Select Top 1 IsNull(WorkDate,'') from WorkingInfo") = "" Then
        Dim rsWork As New ADODB.Recordset
        OpenRsAdd rsWork, "WorkingInfo"
        With rsWork
            .AddNew
            NullValueCheck rsWork
            !Closed = 0
            !ClosedBy = ""
            !CloseTime = ""
            !WorkDate = MMddYY(FindValue("Select getdate()"))
            !opened = 1
            !openedBy = gUser
            !openTime = Format(FindValue("Select getdate()"), "hh:mm")
            !TouchValue = TouchValueGet
            !EnteredBy = gUser
            !TokenNumber = 0
            .Update
        End With
    End If
    
    If gActiveDate = "" Then
        MsgBox gSal + " Active date not found", vbOKOnly + vbInformation
        Exit Function
    End If
        
    gdtStartDate = xLib.dtStartDate(MMddYY(gActiveDate), 4)
    If Month(MMddYY(gActiveDate)) < 4 Then
        gdtStartDate = DateSerial(Year(MMddYY(gActiveDate)) - 1, 4, 1)
    Else
        gdtStartDate = DateSerial(Year(MMddYY(gActiveDate)), 4, 1)
    End If
    gdtLastDate = xLib.dtLastDate(DateAdd("m", 12, gdtStartDate) - 1)
End Function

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

Public Function CheckControlPara()
    gSalesProdVatApp = True
    gSalesVatApp = True
    gPurchProdVatApp = True
    gPurchVatApp = True
    gsQtyDec = FindControlPara("gsQtyDec")
End Function

Public Function TempFileNameGet()
    TempFileNameGet = ""
    Dim rs As New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "select max(name) as name from sysobjects where name like '%TempOth%'", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
    If rs.EOF = False Then
       TempFileNameGet = Mid(rs.Fields("name"), 8, Len(rs.Fields("name")) - 1)
    End If
    rs.Close
    If TempFileNameGet <> "" Then
        TempFileNameGet = "TempOth" + Trim(Str(Val(TempFileNameGet) + 1))
    Else
        TempFileNameGet = "TempOth10001"
    End If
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

Public Function GridSorting(Grid As MSHFlexGrid)
    If Grid.Row = 1 And Grid.RowSel = Grid.Rows - 1 Then
        Grid.Sort = MSHierarchicalFlexGridLib.SortSettings.flexSortGenericAscending
    End If
End Function

Public Sub Connectionopen(mServer As String)
    Dim mconnstr As String
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;Password=;server=" + mServer + ";Initial Catalog=" + gDataBase
    cnnDataBase.ConnectionString = mconnstr
    cnnDataBase.Open
    cnnDataBase.CommandTimeout = 500
End Sub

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

'''''''******   Password setup
'TfatStdLibrary.dll --> Named --> Suchan Standard Library
'Public xlib As New TfatStdLib
'Private Sub Form_Load()
'    Dim mstr As String
'    mstr = "780931980280701511021280980180701001380980380280801790980001080380801201880511601280901511080380880380601880411980280011511401511601380780001880521280"
'    MsgBox xlib.DeCrypt(mstr)
'    Debug.Print xlib.Encrypt(xlib.DeCrypt(mstr))
'End Sub

Public Function IsOpenForm(mformname As String, Optional ShowMessage As Boolean = True) As Boolean
    IsOpenForm = False
    Dim i As Integer
    For i = 0 To Forms.Count - 1
        If UCase(Forms(i).Name) = UCase(mformname) Then
            If ShowMessage = True Then MsgBox gSal + " Form is already active", vbOKOnly + vbInformation
            IsOpenForm = True
            Exit For
        End If
    Next
End Function

Public Function FindControlPara(mMemoryVar) As Integer
    FindControlPara = 0
    Dim rsData As New ADODB.Recordset
    rsData.CursorLocation = adUseClient
    rsData.Open "Select IsNull(Valu,0) from ControlPara where Branch='" + gBranch + "' And MemoryVar='" + mMemoryVar + "'", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
    If rsData.EOF = False Then
        FindControlPara = rsData.Fields(0)
    End If
    rsData.Close
End Function

Public Function UpdateItemRateLastPurch(mCode As String, mRate As Currency)
    If FindData("ItemRates", "Code", "YearCode='" + gYearCode + "' and Code='" + mCode + "' and Branch='" + gBranch + "'") = "" Then
        Dim rsRate As New ADODB.Recordset
        OpenRsAdd rsRate, "ItemRates"
        With rsRate
            .AddNew
            NullValueCheck rsRate
            !Code = mCode
            !YearCode = gYearCode
            !PurcRate = mRate
            !TouchValue = TouchValueGet
            .Update
            .Close
        End With
    Else
        cnnDataBase.Execute "Update ItemRates set PurCRate=" + CStr(mRate) + " Where YearCode='" + gYearCode + "' and Code='" + mCode + "' and Branch='" + gBranch + "'"
    End If
End Function

Public Function UpdateItemRateAvgRate(mCode As String) As Currency
    cnnDataBase.BeginTrans
    Dim mArr() As String, i As Integer, mQty As Currency, mamt As Currency, rsStk As New ADODB.Recordset
    mArr() = Split(mCode, "~")
    For i = 0 To UBound(mArr)
        If Trim(mArr(i)) <> "" Then
            mQty = 0: mamt = 0
            OpenRsView rsStk, "Stock", "Code='" + mArr(i) + "' and Qty>0 and YearCode='" + gYearCode + "' and DocDate<='" + MMddYY(gActiveDate) + "' and Branch='" + gBranch + "' And NotinStock=0", "IsNull(Sum(Qty),0) as Qty,IsNull(Sum(Amt),0) as Amt"
            If rsStk.EOF = False Then
                mamt = rsStk!Amt
                mQty = rsStk!Qty
                If mamt <> 0 And mQty <> 0 Then UpdateItemRateAvgRate = Round(mamt / mQty, 4)
                
                If FindData("ItemRates", "Code", "YearCode='" + gYearCode + "' and Code='" + mArr(i) + "' and Branch='" + gBranch + "'") = "" Then
                    Dim rsRate As New ADODB.Recordset
                    OpenRsAdd rsRate, "ItemRates"
                    With rsRate
                        .AddNew
                        NullValueCheck rsRate
                        !Code = mArr(i)
                        !YearCode = gYearCode
                        !AvgRate = UpdateItemRateAvgRate
                        !TouchValue = TouchValueGet
                        .Update
                        .Close
                    End With
                Else
                    cnnDataBase.Execute "Update ItemRates set AvgRate=" + CStr(UpdateItemRateAvgRate) + " Where YearCode='" + gYearCode + "' and Code='" + mArr(i) + "' and Branch='" + gBranch + "'"
                End If
            End If
            rsStk.Close
        End If
    Next
    cnnDataBase.CommitTrans
End Function

Public Function FindAvgRate(mCode As String) As Currency
    FindAvgRate = FindData("ItemRates", "IsNull(AvgRate,0)", "Code='" + mCode + "' and YearCode='" + gYearCode + "' and Branch='" + gBranch + "'", "N")
End Function

Public Function FindLastPurCRate(mCode As String) As Currency
    FindLastPurCRate = FindData("ItemRates", "IsNull(PurCRate,0)", "Code='" + mCode + "' and YearCode='" + gYearCode + "' and Branch='" + gBranch + "'", "N")
End Function

Public Function ComboNumericText(keyvalue As Integer, keystring As ComboBox, Optional mNegAccept As Boolean = False, Optional mDecimal As Boolean = True)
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

Public Function GetDate() As String
    GetDate = ddmmyyyy(FindValue("Select getdate()"))
End Function

Public Function GetTime() As String
    GetTime = Format(FindValue("Select getdate()"), "hh:mm")
End Function

Public Function DeleteTempFileUnUse()
    Dim rs As New ADODB.Recordset
    OpenRsView rs, "Sysobjects", "Left(Name,7)='Tempoth' and CrDate<'" + MMddYY(DateAdd("d", 1, MMddYY(FindValue("Select getdate()")))) + "'"
    If rs.EOF = False Then
        rs.MoveFirst
        Do While rs.EOF = False
            cnnDataBase.Execute "Drop Table " + rs!Name
            rs.MoveNext
        Loop
    End If
    rs.Close
End Function

Public Function transferintextfile(xcmd As String)
    mFileSno = mFileSno + 1
    Open "c:\testing" + Trim(Str(mFileSno)) + ".txt" For Output As #1 'open file for input'
    Print #1, xcmd
    Close #1
End Function

Public Function ReplaceFieldMultiTable(rsSource As ADODB.Recordset, rsTarg As ADODB.Recordset)
    If rsSource.RecordCount > 0 Then
        Dim i As Integer, X As Integer
        For i = 0 To rsTarg.Fields.Count - 1
            For X = 0 To rsSource.Fields.Count - 1
                If UCase(rsSource.Fields(X).Name) = UCase(rsTarg.Fields(i).Name) Then
                    rsTarg.Fields(i).Value = rsSource.Fields(X).Value
                End If
            Next
        Next
    End If
End Function

Public Function DeleteRecord() As Boolean
    DeleteRecord = False
    Dim mDeleAns As Integer
    mDeleAns = MsgBox(gSal + " Are you sure to Delete this record? ", vbYesNo + vbCritical)
    If mDeleAns = vbYes Then DeleteRecord = True
End Function

Public Function GetTaxPercentage(mTaxCode As String) As Double
    GetTaxPercentage = 0
    Dim rsTax As New ADODB.Recordset
End Function

Public Function ListBoxCollectCheckedValue(mListBox As ListBox) As String
    ListBoxCollectCheckedValue = ""
    If mListBox.ListCount = 0 Then Exit Function
    Dim i As Integer
    For i = 0 To mListBox.ListCount - 1
        mListBox.ListIndex = i
        If mListBox.Selected(i) = True Then
            ListBoxCollectCheckedValue = ListBoxCollectCheckedValue + "'" + mListBox.Text + "',"
        End If
    Next
    If ListBoxCollectCheckedValue <> "" Then ListBoxCollectCheckedValue = Mid(ListBoxCollectCheckedValue, 1, Len(ListBoxCollectCheckedValue) - 1)
End Function

Public Sub UpdateAuditTrail(OptName As String, Optional mType As String = "", Optional mPrefix As String = "        ", Optional mSerial As String = "", Optional mDocDate As Date, Optional mamt As Currency = 0, Optional mOP As String = "", Optional mParty As String = "")
    Dim msql As String
    Dim rsAudit As New ADODB.Recordset
    On Error Resume Next
    mPrefix = xLib.PadR(mPrefix, 8, " ")
    rsAudit.CursorLocation = adUseClient
    rsAudit.Open "Select * from AuditTrail where 1=2", cnnGeneral, adOpenKeyset, adLockOptimistic, adCmdText
    With rsAudit
        .AddNew
        'ReplFields rsAudit
        NullValueCheck rsAudit
        !IDS = gUser
        !EntryDate = MMddYY(GetDate)
        !OptionName = OptName
        !Type = mType
        !Prefix = IIf(IsNull(mPrefix), Space(8), mPrefix)
        !Srl = IIf(IsNull(mSerial), "", mSerial)
        !DocDate = MMddYY(gActiveDate)
        !Amt = mamt
        !OpMode = IIf(IsNull(mOP), "", mOP)
        !Party = Left(IIf(IsNull(mParty), "", mParty), .Fields("Party").DefinedSize)
        !Branch = IIf(IsNull(gBranch), "", Trim(gBranch))
        !CompCode = "001"
        !WorkStation = ""  '''JJJ!WorkStation = gsWorkStation
        Err.Clear
        .Update
        If Err.Number <> 0 Then
            Err.Clear
            .CancelUpdate
        End If
        .Close
    End With
    Set rsAudit = Nothing
End Sub

Public Sub CashReceiveUpdate(msqlstr As String, mMainType As String, mSubType As String, mType As String, mPrefix As String, mSrl As String, mDocDate As String, Optional mFlag As String = "")
    'If bill amt. is Rs.100 then mSqlStr=100~5^500~1^"
    
    'mFlag="R"  --> Receipt
    'mFlag="P"  --> Payment

    Dim mArr() As String, mStr As String, mstr1 As String, i As Integer, mDocTime As String, mTouchValue As Currency
    mStr = "Code,Flag,TouchValue,DocDate,AuthIds,EnteredBy,DocTime,Branch,YearCode,SubType,MainType,"
    mstr1 = "Select '000001' as Code,'" + mFlag + "' as Flag ,'" + CStr(TouchValueGet) + "' as TouchValue,'" + MMddYY(mDocDate) + "' as DocDate,'" + gUser + "' as EnteredBy,'" + gUser + "' as AuthIDS,'" + GetDocTime + "' as DocTime,'" + gBranch + "' as Branch,'" + gYearCode + "' as YearCode,'" + mSubType + "' as  SubType,'" + mMainType + "' as MainType,"
    
    mTouchValue = TouchValueGet
    mArr = Split(msqlstr, "^")
    For i = 0 To UBound(mArr())
        If InStr(mArr(i), "~") <> 0 Then
            mStr = mStr + "Amt" + Trim(Left(mArr(i), InStr(mArr(i), "~") - 1))
            mstr1 = mstr1 + Trim(Mid(mArr(i), InStr(mArr(i), "~") + 1)) + " as " + "Amt" + Trim(Left(mArr(i), InStr(mArr(i), "~") - 1)) + ","
        End If
    Next
    mStr = "Insert into CashCount (" + Mid(mStr, 1, Len(mStr) - 1) + ")" _
        & "Select " + Mid(mstr1, 1, Len(mstr1) - 1)
    cnnDataBase.Execute mStr
End Sub

Public Function GetDocTime() As String
    GetDocTime = Left(FindValue("select convert(Varchar(10),getdate(),114)"), 5)
End Function

Public Function UserRightSetup() As Boolean
    UserRightSetup = True
End Function

