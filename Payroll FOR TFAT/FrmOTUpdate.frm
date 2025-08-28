VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{4AF2E72A-DCAC-11D4-8416-002018C0154A}#2.1#0"; "NewDateC.OCX"
Object = "{4FA875B7-EC86-11D4-91BA-000021F158E4}#1.0#0"; "NumberC.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmOTUpdate 
   BackColor       =   &H00C0E0FF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   8970
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   13380
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8970
   ScaleWidth      =   13380
   Begin VB.CommandButton CmdGenerate 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "Generate"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1440
      Width           =   1695
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      FillColor       =   &H00FDDCA4&
      ForeColor       =   &H80000008&
      Height          =   560
      Left            =   0
      ScaleHeight     =   525
      ScaleWidth      =   14985
      TabIndex        =   0
      Top             =   0
      Width           =   15015
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   12840
         TabIndex        =   1
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "FrmOTUpdate.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   526128
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Salary Update"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   2
         Top             =   120
         Width           =   4215
      End
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   12000
      TabIndex        =   4
      Top             =   1440
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmOTUpdate.frx":07BE
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   526136
   End
   Begin Numbers.NumberC TxtValue 
      Height          =   345
      Left            =   1545
      TabIndex        =   5
      Top             =   4080
      Visible         =   0   'False
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   609
      Decimals        =   1
      CheckRange      =   -1  'True
      HighValue       =   "999999"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Appearance      =   0
      BackColor       =   16772846
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridData 
      Height          =   6735
      Left            =   120
      TabIndex        =   6
      Top             =   2040
      Width           =   13095
      _ExtentX        =   23098
      _ExtentY        =   11880
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   350
      BackColorFixed  =   15919837
      BackColorBkg    =   15919837
      GridColorFixed  =   0
      GridLinesFixed  =   1
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin NewDateC.NewDate txtDate 
      Height          =   330
      Left            =   1560
      TabIndex        =   7
      Top             =   840
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   582
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      StartDate       =   41498
      LastDate        =   41498
      Text            =   "29/03/03"
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Atten Date :"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Index           =   17
      Left            =   240
      TabIndex        =   8
      Top             =   840
      Width           =   1095
   End
End
Attribute VB_Name = "FrmOTUpdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub CmdGenerate_Click()
        If txtDate.Text = "" Then Exit Sub
        Dim mstr As String
        mstr = DatePart("w", txtDate.Text, vbSunday)
         If mstr = 5 Then
            Dim rsAtten As New ADODB.Recordset
            rsAtten.Open "Select Empid,(select Name From Employee Where EMpid = Inoutdetails.Empid) as Name,ADate,InTime,OutTime,Case When  Datediff(HH,intime,Outtime)<0 then 0 Else Datediff(HH,intime,Outtime) End as diff from inOutdetails   Where ADate =  '" & Format(txtDate.Text, "dd-mmm-yyyy") & "'", Xmain.gsDbDbf, adOpenStatic, adLockBatchOptimistic
            If rsAtten.EOF <> True Then
                Set GridData.DataSource = rsAtten
            Else
                Set GridData.DataSource = Nothing
            End If
            rsAtten.Close
         End If
         GridData.ColWidth(0) = 0
End Sub

Private Sub cmdSave_Click()
    If GridData.Cols = 3 Then Exit Sub
    Xmain.gsDbDbf.BeginTrans
        Dim i As Integer
        For i = 1 To GridData.Rows - 1
            If GridData.TextMatrix(i, 4) <> "1900-01-01 00:00:00.000" And GridData.TextMatrix(i, 5) <> "1900-01-01 00:00:00.000" Then
            If FindValue("Select isnull(empid,'') From OTDetails Where Empid ='" + GridData.TextMatrix(i, 1) + "' and ADate = '" + GridData.TextMatrix(i, 3) + "'") = "" Then
                Dim rsAtten As New ADODB.Recordset
                OpenRsAdd rsAtten, "OTDetails"
                    With rsAtten
                        .AddNew
                        NullValueCheck rsAtten
                        !InTime = GridData.TextMatrix(i, 4)
                        !Outtime = GridData.TextMatrix(i, 5)
                        !TouchValue = Val(Format(Now, "YYYYMMDDHHMM"))
                        !AuthIds = FrmPassWord.gUser
                        !Empid = GridData.TextMatrix(i, 1)
                        !ADate = Format(GridData.TextMatrix(i, 3), "dd-mmm-yyyy")
                        !Hrs = DateDiff("H", !InTime, !Outtime)
                        .Update
                    End With
                rsAtten.Close
                Xmain.gsDbDbf.Execute "Delete From Inoutdetails Where Empid ='" + GridData.TextMatrix(i, 1) + "' and ADate = '" + GridData.TextMatrix(i, 3) + "'"
            End If
            End If
        Next
    Xmain.gsDbDbf.CommitTrans
    GridData.Clear
    GridData.Rows = 2
End Sub

Public Function OpenRsAdd(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
    On Error Resume Next
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), Xmain.gsDbDbf, adOpenKeyset, adLockPessimistic, adCmdText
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


