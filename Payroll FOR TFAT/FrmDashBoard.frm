VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmDashBoard 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   ClientHeight    =   9540
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   14505
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   9540
   ScaleWidth      =   14505
   Begin ComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   14
      Top             =   9165
      Width           =   14505
      _ExtentX        =   25585
      _ExtentY        =   661
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   1
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   8819
            MinWidth        =   8819
            TextSave        =   ""
            Key             =   ""
            Object.Tag             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton Command7 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "Pilger LG-30"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   4320
      Width           =   2175
   End
   Begin VB.CommandButton Command6 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "Pilger LG -75"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   3600
      Width           =   2175
   End
   Begin VB.CommandButton Command5 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "Sectionwise Absent Foreman"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   2880
      Width           =   2175
   End
   Begin VB.CommandButton Command4 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "Sectionwise Absent Sr. Helper"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   2160
      Width           =   2175
   End
   Begin VB.CommandButton Command3 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "8 Hours / 12 Hours Worker In Out "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   1440
      Width           =   2175
   End
   Begin VB.CommandButton Command1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "Shiftwise / Plantwise Worker In Out Summary"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   720
      Width           =   2175
   End
   Begin VB.ComboBox CmbShift 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Height          =   345
      Left            =   7320
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   240
      Visible         =   0   'False
      Width           =   1215
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridAbsent 
      Height          =   8295
      Left            =   240
      TabIndex        =   0
      Top             =   720
      Width           =   9135
      _ExtentX        =   16113
      _ExtentY        =   14631
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   400
      BackColorFixed  =   8421376
      ForeColorFixed  =   16777215
      BackColorBkg    =   16777215
      GridLinesFixed  =   1
      AllowUserResizing=   3
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
      _Band(0).TextStyleBand=   0
   End
   Begin XButtons.XButton Command2 
      Height          =   465
      Left            =   4080
      TabIndex        =   2
      Top             =   120
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "Transfer"
      Picture         =   "FrmDashBoard.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   329114
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   8295
      Left            =   9720
      TabIndex        =   5
      Top             =   720
      Width           =   8295
      _ExtentX        =   14631
      _ExtentY        =   14631
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   400
      BackColorFixed  =   8421376
      ForeColorFixed  =   16777215
      BackColorBkg    =   16777215
      GridLinesFixed  =   1
      AllowUserResizing=   3
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
      _Band(0).TextStyleBand=   0
   End
   Begin XButtons.XButton cmdExcel2 
      Height          =   465
      Left            =   13680
      TabIndex        =   6
      Top             =   120
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "Transfer"
      Picture         =   "FrmDashBoard.frx":0872
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   329114
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridSumm 
      Height          =   8295
      Left            =   9720
      TabIndex        =   15
      Top             =   720
      Visible         =   0   'False
      Width           =   9135
      _ExtentX        =   16113
      _ExtentY        =   14631
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   400
      BackColorFixed  =   8421376
      ForeColorFixed  =   16777215
      BackColorBkg    =   16777215
      GridLinesFixed  =   1
      AllowUserResizing=   3
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
      _Band(0).TextStyleBand=   0
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Plantwise Worker Req. Summary"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   9840
      TabIndex        =   7
      Top             =   240
      Visible         =   0   'False
      Width           =   3255
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Shift"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   6480
      TabIndex        =   3
      Top             =   240
      Visible         =   0   'False
      Width           =   450
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Shiftwise Worker In Out Report"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   240
      TabIndex        =   1
      Top             =   240
      Visible         =   0   'False
      Width           =   3255
   End
End
Attribute VB_Name = "FrmDashBoard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmbLocation_LostFocus()
   Dim mRs As New ADODB.Recordset
   Set mRs = Nothing
   If UCase(CmbLocation.Text) = "ALL" Then
        mStr = " Select Crewsize.plant,Crewsize.Shift, Crewsize.Department," _
        & " Crewsize.Division,Crewsize.DyDivision,Crewsize.Section,Crewsize.Post, " _
        & " isnull(Total,0) as Total,Crewsize.Noofworkers,Isnull(TempDataAtten.Present,0) as Present, " _
        & " Case When Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0)<0 then 0 Else  Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0) End as Absent,Isnull(TempDataAtten.Leave,0) as Leave from Crewsize " _
        & " Left outer join Tempdataatten On CrewSize.Plant = TempDataAtten.Location " _
        & " And  Crewsize.Division = TempDataAtten.Division   And CrewSize.Section = TempDataAtten.Section and " _
        & " Crewsize.Post = Tempdataatten.Post And Crewsize.Shift = Tempdataatten.Shift " _
        & " Order By  Crewsize.Plant,Crewsize.Shift"
            Dim mRec As New ADODB.Recordset
            mRec.Open mStr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
            GridAbsent.Rows = 2
            GridAbsent.Cols = 13
            Dim i As Integer
            i = 0
            
            GridAbsent.TextMatrix(i, 1) = "Location "
            GridAbsent.TextMatrix(i, 2) = "Shift "
            GridAbsent.TextMatrix(i, 3) = "Department "
            GridAbsent.TextMatrix(i, 4) = "Division "
            GridAbsent.TextMatrix(i, 5) = "Dy. Division "
            GridAbsent.TextMatrix(i, 6) = "Section "
            GridAbsent.TextMatrix(i, 7) = "Post "
            GridAbsent.TextMatrix(i, 8) = "Total Emp."
            GridAbsent.TextMatrix(i, 9) = "Nos Worker(Req.) "
            GridAbsent.TextMatrix(i, 10) = "Present "
            GridAbsent.TextMatrix(i, 11) = "Absent "
            GridAbsent.TextMatrix(i, 12) = "Leave "
            i = 1
            If mRec.EOF <> True Then
                Do While mRec.EOF <> True
                    GridAbsent.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                    GridAbsent.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                    GridAbsent.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                    GridAbsent.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                    GridAbsent.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                    GridAbsent.TextMatrix(i, 6) = IIf(IsNull(mRec.Fields(5)) = True, "", mRec.Fields(5))
                    GridAbsent.TextMatrix(i, 7) = IIf(IsNull(mRec.Fields(6)) = True, "", mRec.Fields(6))
                    GridAbsent.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(7)) = True, 0, mRec.Fields(7))
                    GridAbsent.TextMatrix(i, 9) = IIf(IsNull(mRec.Fields(8)) = True, 0, mRec.Fields(8))
                    GridAbsent.TextMatrix(i, 10) = IIf(IsNull(mRec.Fields(9)) = True, 0, mRec.Fields(9))
                    GridAbsent.TextMatrix(i, 11) = IIf(IsNull(mRec.Fields(10)) = True, 0, mRec.Fields(10))
                    GridAbsent.TextMatrix(i, 12) = IIf(IsNull(mRec.Fields(11)) = True, 0, mRec.Fields(11))
'                    Dim j As Integer
'                        For j = 1 To 12
'                            GridAbsent.Row = i
'                            GridAbsent.Col = j
'                            If i Mod 2 = 0 Then
'                                GridAbsent.CellBackColor = &HDAF3CF 'light green
'                            Else
'                                GridAbsent.CellBackColor = vbWhite
'                            End If
'                        Next
                    i = i + 1
                    GridAbsent.Rows = GridAbsent.Rows + 1
                    mRec.MoveNext
                Loop
            End If
            mRec.Close
            GridAbsent.WordWrap = True
            GridAbsent.RowHeight(0) = 500
            GridAbsent.ColWidth(0) = 0
            GridAbsent.ColWidth(3) = 2000
            GridAbsent.ColWidth(4) = 2000
            GridAbsent.ColWidth(5) = 2000
            GridAbsent.ColWidth(6) = 2000
            GridAbsent.ColWidth(7) = 2000
            GridAbsent.Rows = GridAbsent.Rows + 1
            
            
            mStr = " Select 'TOTAL'," _
                & " sum(isnull(Total,0)) as Total,sum(Crewsize.Noofworkers) as NoofWorkers,sum(Isnull(TempDataAtten.Present,0)) as Present, " _
                & " Sum(Case When Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0)<0 then 0 Else  Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0) End) as Absent,sum(Isnull(TempDataAtten.Leave,0)) as Leave from Crewsize " _
                & " Left outer join Tempdataatten On CrewSize.Plant = TempDataAtten.Location " _
                & " And  Crewsize.Division = TempDataAtten.Division   And CrewSize.Section = TempDataAtten.Section and " _
                & " Crewsize.Post = Tempdataatten.Post And Crewsize.Shift = Tempdataatten.Shift "
                
            mRec.Open mStr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
            If mRec.EOF <> True Then
                Do While mRec.EOF <> True
                    GridAbsent.TextMatrix(i, 1) = "TOTAL "
                    GridAbsent.TextMatrix(i, 2) = " "
                    GridAbsent.TextMatrix(i, 3) = " "
                    GridAbsent.TextMatrix(i, 4) = " "
                    GridAbsent.TextMatrix(i, 5) = " "
                    GridAbsent.TextMatrix(i, 6) = " "
                    GridAbsent.TextMatrix(i, 7) = " "
                    
                    
                    GridAbsent.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                    GridAbsent.TextMatrix(i, 9) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                    GridAbsent.TextMatrix(i, 10) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                    GridAbsent.TextMatrix(i, 11) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                    GridAbsent.TextMatrix(i, 12) = IIf(IsNull(mRec.Fields(5)) = True, "", mRec.Fields(5))
                    
                        For j = 1 To 12
                            GridAbsent.Row = i
                            GridAbsent.Col = j
                            GridAbsent.CellBackColor = &H808000
                            GridAbsent.CellForeColor = vbWhite
                        Next
                    i = i + 1
                    GridAbsent.Rows = GridAbsent.Rows + 1
                    mRec.MoveNext
                Loop
            End If
            mRec.Close
            
   Else
        mStr = " Select Crewsize.plant,Crewsize.Shift, Crewsize.Department," _
        & " Crewsize.Division,Crewsize.DyDivision,Crewsize.Section,Crewsize.Post, " _
        & " isnull(Total,0) as Total,Crewsize.Noofworkers,Isnull(TempDataAtten.Present,0) as Present, " _
        & " Case When Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0)<0 then 0 Else  Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0) End as Absent,Isnull(TempDataAtten.Leave,0) as Leave from Crewsize " _
        & " Left outer join Tempdataatten On CrewSize.Plant = TempDataAtten.Location " _
        & " And  Crewsize.Division = TempDataAtten.Division   And CrewSize.Section = TempDataAtten.Section and " _
        & " Crewsize.Post = Tempdataatten.Post And Crewsize.Shift = Tempdataatten.Shift Where Crewsize.Plant = '" + CmbLocation.Text + "'" _
        & " Order By  Crewsize.Plant,Crewsize.Shift"
        
        
       ' Dim mRec As New ADODB.Recordset
            mRec.Open mStr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
            GridAbsent.Rows = 2
            GridAbsent.Cols = 13
          '  Dim i As Integer
            i = 0
            
            GridAbsent.TextMatrix(i, 1) = "Location "
            GridAbsent.TextMatrix(i, 2) = "Shift "
            GridAbsent.TextMatrix(i, 3) = "Department "
            GridAbsent.TextMatrix(i, 4) = "Division "
            GridAbsent.TextMatrix(i, 5) = "Dy. Division "
            GridAbsent.TextMatrix(i, 6) = "Section "
            GridAbsent.TextMatrix(i, 7) = "Post "
            GridAbsent.TextMatrix(i, 8) = "Total Emp."
            GridAbsent.TextMatrix(i, 9) = "Nos Worker(Req.) "
            GridAbsent.TextMatrix(i, 10) = "Present "
            GridAbsent.TextMatrix(i, 11) = "Absent "
            GridAbsent.TextMatrix(i, 12) = "Leave "
            i = 1
            If mRec.EOF <> True Then
                Do While mRec.EOF <> True
                    GridAbsent.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                    GridAbsent.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                    GridAbsent.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                    GridAbsent.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                    GridAbsent.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                    GridAbsent.TextMatrix(i, 6) = IIf(IsNull(mRec.Fields(5)) = True, "", mRec.Fields(5))
                    GridAbsent.TextMatrix(i, 7) = IIf(IsNull(mRec.Fields(6)) = True, "", mRec.Fields(6))
                    GridAbsent.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(7)) = True, 0, mRec.Fields(7))
                    GridAbsent.TextMatrix(i, 9) = IIf(IsNull(mRec.Fields(8)) = True, 0, mRec.Fields(8))
                    GridAbsent.TextMatrix(i, 10) = IIf(IsNull(mRec.Fields(9)) = True, 0, mRec.Fields(9))
                    GridAbsent.TextMatrix(i, 11) = IIf(IsNull(mRec.Fields(10)) = True, 0, mRec.Fields(10))
                    GridAbsent.TextMatrix(i, 12) = IIf(IsNull(mRec.Fields(11)) = True, 0, mRec.Fields(11))
'                   ' Dim j As Integer
'                        For j = 1 To 12
'                            GridAbsent.Row = i
'                            GridAbsent.Col = j
'                            If i Mod 2 = 0 Then
'                                GridAbsent.CellBackColor = &HDAF3CF 'light green
'                            Else
'                                GridAbsent.CellBackColor = vbWhite
'                            End If
'                        Next
                    i = i + 1
                    GridAbsent.Rows = GridAbsent.Rows + 1
                    mRec.MoveNext
                Loop
            End If
            mRec.Close
            GridAbsent.WordWrap = True
            GridAbsent.RowHeight(0) = 500
            GridAbsent.ColWidth(0) = 0
            GridAbsent.ColWidth(3) = 2000
            GridAbsent.ColWidth(4) = 2000
            GridAbsent.ColWidth(5) = 2000
            GridAbsent.ColWidth(6) = 2000
            GridAbsent.ColWidth(7) = 2000
            GridAbsent.Rows = GridAbsent.Rows + 1
            
            
            
            mStr = " Select 'TOTAL'," _
                & " sum(isnull(Total,0)) as Total,sum(Crewsize.Noofworkers) as NoofWorkers,sum(Isnull(TempDataAtten.Present,0)) as Present, " _
                & " Sum(Case When Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0)<0 then 0 Else  Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0) End) as Absent,sum(Isnull(TempDataAtten.Leave,0)) as Leave from Crewsize " _
                & " Left outer join Tempdataatten On CrewSize.Plant = TempDataAtten.Location " _
                & " And  Crewsize.Division = TempDataAtten.Division   And CrewSize.Section = TempDataAtten.Section and " _
                & " Crewsize.Post = Tempdataatten.Post And Crewsize.Shift = Tempdataatten.Shift Where Crewsize.plant = '" + CmbLocation.Text + "'"
                
            mRec.Open mStr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
            If mRec.EOF <> True Then
                Do While mRec.EOF <> True
                    GridAbsent.TextMatrix(i, 1) = "TOTAL "
                    GridAbsent.TextMatrix(i, 2) = " "
                    GridAbsent.TextMatrix(i, 3) = " "
                    GridAbsent.TextMatrix(i, 4) = " "
                    GridAbsent.TextMatrix(i, 5) = " "
                    GridAbsent.TextMatrix(i, 6) = " "
                    GridAbsent.TextMatrix(i, 7) = " "
                    
                    
                    GridAbsent.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                    GridAbsent.TextMatrix(i, 9) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                    GridAbsent.TextMatrix(i, 10) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                    GridAbsent.TextMatrix(i, 11) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                    GridAbsent.TextMatrix(i, 12) = IIf(IsNull(mRec.Fields(5)) = True, "", mRec.Fields(5))
                    
                        For j = 1 To 12
                            GridAbsent.Row = i
                            GridAbsent.Col = j
                            GridAbsent.CellBackColor = &H808000
                            GridAbsent.CellForeColor = vbWhite
                        Next
                    i = i + 1
                    GridAbsent.Rows = GridAbsent.Rows + 1
                    mRec.MoveNext
                Loop
            End If
            mRec.Close
            
   
   End If
End Sub

Private Sub CmbShift_Click()
  ' Dim mRs As New ADODB.Recordset
  ' Set mRs = Nothing
   If CmbShift.Text = "ALL" Or CmbShift.Text = "" Then
       mStr = " Select Crewsize.plant,Crewsize.Shift, " _
        & " Crewsize.Post, " _
        & " sum(Crewsize.Noofworkers) as NosWorker,Sum(isnull(Total,0)) as Total," _
        & " sum(Isnull(TempDataAtten.Present,0)) as Present, " _
        & " sum(Case When Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0)<0 then 0 Else  Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0) End) as Absent, " _
        & " sum(Isnull(TempDataAtten.Leave,0)) as Leave from Crewsize " _
        & " Left outer join Tempdataatten On CrewSize.Plant = TempDataAtten.Location " _
        & " And  Crewsize.Division = TempDataAtten.Division   And CrewSize.Section = TempDataAtten.Section and " _
        & " Crewsize.Post = Tempdataatten.Post And Crewsize.Shift = Tempdataatten.Shift " _
        & " Group By CrewSize.Plant,Crewsize.Shift,Crewsize.Post Order By  Crewsize.Plant,Crewsize.Shift"
   Else
       mStr = " Select Crewsize.plant,Crewsize.Shift, " _
        & " Crewsize.Post, " _
        & " sum(Crewsize.Noofworkers) as NosWorker,Sum(isnull(Total,0)) as Total," _
        & " sum(Isnull(TempDataAtten.Present,0)) as Present, " _
        & " sum(Case When Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0)<0 then 0 Else  Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0) End) as Absent, " _
        & " sum(Isnull(TempDataAtten.Leave,0)) as Leave from Crewsize " _
        & " Left outer join Tempdataatten On CrewSize.Plant = TempDataAtten.Location " _
        & " And  Crewsize.Division = TempDataAtten.Division   And CrewSize.Section = TempDataAtten.Section and " _
        & " Crewsize.Post = Tempdataatten.Post And Crewsize.Shift = Tempdataatten.Shift Where Crewsize.shift='" + CmbShift.Text + "'" _
        & " Group By CrewSize.Plant,Crewsize.Shift,Crewsize.Post Order By  Crewsize.Plant,Crewsize.Shift"
   End If
    Dim mRec As New ADODB.Recordset
    mRec.Open mStr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
    GridAbsent.Rows = 2
    GridAbsent.Cols = 10
    Dim i As Integer
    i = 0
    GridAbsent.TextMatrix(i, 1) = "Location "
    GridAbsent.TextMatrix(i, 2) = "Shift "
    GridAbsent.TextMatrix(i, 3) = "Post "
    GridAbsent.TextMatrix(i, 4) = "Nos Worker(Req.) "
    GridAbsent.TextMatrix(i, 5) = "Total emp. "
    GridAbsent.TextMatrix(i, 6) = "Pending/Excess "
    GridAbsent.TextMatrix(i, 7) = "Present "
    GridAbsent.TextMatrix(i, 8) = "Absent "
    GridAbsent.TextMatrix(i, 9) = "Leave "
    
    Dim mNosReq As Double, mNosEmp As Double, mNosPend As Double
    Dim mTotNosReq As Double, mTotNosEmp As Double, mtotNosPend As Double
    Dim mNosPresent As Double, mNosAbsent As Double, mNosLeave As Double
    Dim mTotnosPresent As Double, mTotNosAbsent As Double, mTotNosLeave As Double
    i = 1
    Dim mPlant As String
    Dim j As Integer
    If mRec.EOF <> True Then
        Do While mRec.EOF <> True
            If mPlant <> "" And mPlant <> mRec!Plant Then
                GridAbsent.TextMatrix(i, 4) = mNosReq
                GridAbsent.TextMatrix(i, 5) = mNosEmp
                GridAbsent.TextMatrix(i, 6) = mNosPend
                GridAbsent.TextMatrix(i, 7) = mNosPresent
                GridAbsent.TextMatrix(i, 8) = mNosAbsent
                GridAbsent.TextMatrix(i, 9) = mNosLeave
                For j = 1 To 9
                    GridAbsent.Row = i
                    GridAbsent.Col = j
                    GridAbsent.CellBackColor = &HDAF3CF 'light green
                    GridAbsent.CellFontBold = True
                Next
                i = i + 1
                GridAbsent.Rows = GridAbsent.Rows + 1
                GridAbsent.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                GridAbsent.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                GridAbsent.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                GridAbsent.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                GridAbsent.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                GridAbsent.TextMatrix(i, 6) = Val(GridAbsent.TextMatrix(i, 4)) - Val(GridAbsent.TextMatrix(i, 5))
                GridAbsent.TextMatrix(i, 7) = IIf(IsNull(mRec.Fields(5)) = True, "", mRec.Fields(5))
                GridAbsent.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, "", mRec.Fields(6))
                GridAbsent.TextMatrix(i, 9) = IIf(IsNull(mRec.Fields(7)) = True, 0, mRec.Fields(7))
                    mNosReq = IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mNosPresent = IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mNosPend = Val(GridAbsent.TextMatrix(i, 6))
                
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(GridAbsent.TextMatrix(i, 6))
                
            Else
                GridAbsent.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                GridAbsent.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                GridAbsent.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                GridAbsent.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                GridAbsent.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                GridAbsent.TextMatrix(i, 6) = Val(GridAbsent.TextMatrix(i, 4)) - Val(GridAbsent.TextMatrix(i, 5))
                GridAbsent.TextMatrix(i, 7) = IIf(IsNull(mRec.Fields(5)) = True, "", mRec.Fields(5))
                GridAbsent.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, "", mRec.Fields(6))
                GridAbsent.TextMatrix(i, 9) = IIf(IsNull(mRec.Fields(7)) = True, 0, mRec.Fields(7))
                mNosReq = mNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = mNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = mNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = mNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mNosPresent = mNosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mNosPend = mNosPend + Val(GridAbsent.TextMatrix(i, 6))
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(GridAbsent.TextMatrix(i, 6))
            End If
            mPlant = IIf(IsNull(mRec!Plant) = True, "", mRec!Plant)
            i = i + 1
            GridAbsent.Rows = GridAbsent.Rows + 1
            mRec.MoveNext
        Loop
    End If
    mRec.Close
    GridAbsent.WordWrap = True
    GridAbsent.RowHeight(0) = 500
    GridAbsent.ColWidth(0) = 0
    GridAbsent.ColWidth(3) = 2000
    GridAbsent.ColWidth(4) = 2000
    GridAbsent.ColWidth(5) = 1000
    GridAbsent.ColWidth(6) = 1500
    GridAbsent.ColWidth(7) = 800
    GridAbsent.ColWidth(8) = 1000
    GridAbsent.ColWidth(9) = 1000
    GridAbsent.TextMatrix(i, 4) = Val(mNosReq)
    GridAbsent.TextMatrix(i, 5) = Val(mNosEmp)
    GridAbsent.TextMatrix(i, 6) = Val(mNosPend)
    GridAbsent.TextMatrix(i, 7) = Val(mNosPresent)
    GridAbsent.TextMatrix(i, 8) = Val(mNosAbsent)
    GridAbsent.TextMatrix(i, 9) = Val(mNosLeave)
                For j = 1 To 9
                    GridAbsent.Row = i
                    GridAbsent.Col = j
                    GridAbsent.CellBackColor = &HDAF3CF 'light green
                    GridAbsent.CellFontBold = True
                Next
    
    i = GridAbsent.Rows
    GridAbsent.Rows = GridAbsent.Rows + 1
    
    GridAbsent.TextMatrix(i, 1) = "Grand Total "
    GridAbsent.TextMatrix(i, 4) = Val(mTotNosReq)
    GridAbsent.TextMatrix(i, 5) = Val(mTotNosEmp)
    GridAbsent.TextMatrix(i, 6) = Val(mtotNosPend)
    GridAbsent.TextMatrix(i, 7) = Val(mTotnosPresent)
    GridAbsent.TextMatrix(i, 8) = Val(mTotNosAbsent)
    GridAbsent.TextMatrix(i, 9) = Val(mTotNosLeave)
            For j = 1 To 9
                    GridAbsent.Row = i
                    GridAbsent.Col = j
                    GridAbsent.CellBackColor = &H808000    'light green
                    GridAbsent.CellFontBold = True
                    GridAbsent.CellForeColor = vbWhite
            Next

End Sub

Private Sub Command1_Click()
    Grid.Visible = True
    GridSumm.Visible = True
    Form_Load
End Sub

Private Sub Command2_Click()
    Dim Excel As Excel.Application, WorkBook As WorkBook, wSheet As Worksheet, mFactor As Currency, mRow As Integer, mCol As Integer
    Set Excel = New Excel.Application
    Set WorkBook = Excel.Workbooks.Add
    Set wSheet = WorkBook.ActiveSheet
    With wSheet.Rows
        'Report Heading
        mRow = 1
        .Cells(3, 1) = GridAbsent.TextMatrix(1, 0)
        .Cells(4, 1) = GridAbsent.TextMatrix(1, 0)
        .Cells(5, 1) = GridAbsent.TextMatrix(1, 0)
        .Font.Name = GridAbsent.Font.Name
        .Font.Size = GridAbsent.Font.Size
        Dim n As Integer, i As Integer
        For i = 0 To GridAbsent.Rows - 1
            mCol = 0
            For n = GridAbsent.FixedCols To GridAbsent.Cols - 1
                .Cells(mRow, n) = GridAbsent.TextMatrix(i, n)
            Next
            mRow = mRow + 1
        Next
        wSheet.Columns("A:Z").AutoFit
    End With
    Me.MousePointer = vbDefault
    Excel.Visible = True

End Sub

Private Sub Command3_Click()
    Grid.Clear
    GridAbsent.Clear
    Grid.Visible = True
    GridSumm.Visible = False
    GridAbsent.FixedCols = 1
    If FindValue("Select Name from Sysobjects where Name='TempDataAtten'") <> "" Then
        Xmain.gsDbDbf.Execute "Drop Table TempDataAtten "
    End If
    
    If FindValue("Select Name from Sysobjects where Name='TempDataAtten1'") <> "" Then
        Xmain.gsDbDbf.Execute "Drop Table TempDataAtten1 "
    End If
    FrmDashBoard.StatusBar1.SimpleText = "8 Hours / 12 Hours Worker In Out "
    
   mStr = " Select * into TempDataAtten1 from (Select Count(isnull(employee.empid,0)) as Total, F007 as Location,Dept.Name as Department,F002 as Division,Shift.Name as Shift," _
        & " f003 as dydivision,f004 as Section,Post.name as post,isnull((select Count(*) From Inoutdetails I Where " _
        & " I.empid = employee.Empid And Convert(varchar(10),ADate,103) = convert(varchar(10),getDate()-1,103)  And " _
        & " I.Intime <>'1900-01-01 00:00:00.000'),0) as Present, " _
        & " Count(Isnull(Employee.Empid,0))-isnull((select Count(*) From Inoutdetails I Where " _
        & " I.empid = employee.Empid And Convert(varchar(10),ADate,103) = convert(varchar(10),getDate()-1,103)  And " _
        & " I.Intime <>'1900-01-01 00:00:00.000'),0) as Absent, " _
        & " isnull((select distinct Count(empid)  from leaveappl where  Convert(nvarchar(11), getdate()-1, 113)" _
        & " between LeaveAppl.FromDt  And LeaveAppl.todt and empid =employee.empid),0) as Leave,HrsPerDay    from  employee " _
        & " inner join Addon@E on Employee.empid = addon@e.code " _
        & " inner join post on post.code = employee.postno inner join dept on dept.code = employee.Deptno " _
        & "  Inner Join Shift  On  Shift.Code = Employee.Shift " _
        & "  Where  Employee.Status ='W' " _
        & " Group By Employee.Empid,F007,Dept.Name,F002,f003,f004,Post.name,Shift.name,HrsPerDay " _
        & "   ) as a "
    
    
    Xmain.gsDbDbf.Execute mStr
    
    mStr = "Select * into TempDataAtten from (Select Location,Department,Division,Shift,Dydivision,Section,post," _
        & " Sum(Total) as Total,Sum(Present) as Present,Sum(Absent) as Absent,Sum(Leave) as Leave,HrsPerDay from tempdataatten1 " _
        & " Group by Location,Department,Division,Shift,Dydivision,Section,post,HrsPerDay) as a "
    
    Xmain.gsDbDbf.Execute mStr
    
    
    mStr = " Select Crewsize.plant,Crewsize.Shift, " _
        & " Crewsize.Post, " _
        & " sum(Crewsize.Noofworkers) as NosWorker,Sum(isnull(Total,0)) as Total," _
        & " sum(Isnull(TempDataAtten.Present,0)) as Present, " _
        & " sum(Case When Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0)<0 then 0 Else  Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0) End) as Absent, " _
        & " sum(Isnull(TempDataAtten.Leave,0)) as Leave from Crewsize " _
        & " Left outer join Tempdataatten On CrewSize.Plant = TempDataAtten.Location " _
        & " And  Crewsize.Division = TempDataAtten.Division And CrewSize.Section = TempDataAtten.Section and " _
        & " Crewsize.Post = Tempdataatten.Post And Crewsize.Shift = Tempdataatten.Shift Where Crewsize.Shift in ('1st.','2nd.','Gen.') " _
        & " Group By CrewSize.Plant,Crewsize.Shift,Crewsize.Post Order By  Crewsize.Plant,Crewsize.Shift"
    
    Dim mRec As New ADODB.Recordset
    mRec.Open mStr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
    GridAbsent.Rows = 2
    GridAbsent.Cols = 10
    Dim i As Integer
    i = 0
    GridAbsent.TextMatrix(i, 1) = "Location "
    GridAbsent.TextMatrix(i, 2) = "Shift "
    GridAbsent.TextMatrix(i, 3) = "Post "
    GridAbsent.TextMatrix(i, 4) = "Req. Emp. "
    GridAbsent.TextMatrix(i, 5) = "Total emp. "
    GridAbsent.TextMatrix(i, 6) = "Pending / Excess "
    GridAbsent.TextMatrix(i, 7) = "Present "
    GridAbsent.TextMatrix(i, 8) = "Absent "
    GridAbsent.TextMatrix(i, 9) = "Leave "
    
    Dim mNosReq As Double, mNosEmp As Double, mNosPend As Double
    Dim mTotNosReq As Double, mTotNosEmp As Double, mtotNosPend As Double
    Dim mNosPresent As Double, mNosAbsent As Double, mNosLeave As Double
    Dim mTotnosPresent As Double, mTotNosAbsent As Double, mTotNosLeave As Double
    i = 1
    Dim mPlant As String
    Dim j As Integer
    If mRec.EOF <> True Then
        Do While mRec.EOF <> True
            If mPlant <> "" And mPlant <> IIf(IsNull(mRec!Plant) = True, "", mRec!Plant) Then
                GridAbsent.TextMatrix(i, 4) = Val(mNosReq)
                GridAbsent.TextMatrix(i, 5) = Val(mNosEmp)
                GridAbsent.TextMatrix(i, 6) = Val(mNosPend)
                GridAbsent.TextMatrix(i, 7) = Val(mNosPresent)
                GridAbsent.TextMatrix(i, 8) = Val(mNosAbsent)
                GridAbsent.TextMatrix(i, 9) = Val(mNosLeave)
                For j = 1 To 9
                    GridAbsent.Row = i
                    GridAbsent.Col = j
                    GridAbsent.CellBackColor = &HDAF3CF 'light green
                    GridAbsent.CellFontBold = True
                Next
                i = i + 1
                GridAbsent.Rows = GridAbsent.Rows + 1
                GridAbsent.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                GridAbsent.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                GridAbsent.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                GridAbsent.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                GridAbsent.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                GridAbsent.TextMatrix(i, 6) = Val(GridAbsent.TextMatrix(i, 4)) - Val(GridAbsent.TextMatrix(i, 5))
                
                GridAbsent.TextMatrix(i, 7) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                
                GridAbsent.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, "", mRec.Fields(6))
                GridAbsent.TextMatrix(i, 9) = IIf(IsNull(mRec.Fields(7)) = True, 0, mRec.Fields(7))
                
                
                mNosReq = IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mNosPresent = IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mNosPend = Val(GridAbsent.TextMatrix(i, 6))
                
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(GridAbsent.TextMatrix(i, 6))
                
            Else
                GridAbsent.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                GridAbsent.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                GridAbsent.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                GridAbsent.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                GridAbsent.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                GridAbsent.TextMatrix(i, 6) = Val(GridAbsent.TextMatrix(i, 4)) - Val(GridAbsent.TextMatrix(i, 5))
                
                GridAbsent.TextMatrix(i, 7) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                
                GridAbsent.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, "", mRec.Fields(6))
                GridAbsent.TextMatrix(i, 9) = IIf(IsNull(mRec.Fields(7)) = True, 0, mRec.Fields(7))
                
                mNosReq = mNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = mNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = mNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = mNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                
                mNosPresent = mNosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                
                mNosPend = mNosPend + Val(GridAbsent.TextMatrix(i, 6))
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(GridAbsent.TextMatrix(i, 6))
            End If
            mPlant = IIf(IsNull(mRec!Plant) = True, "", mRec!Plant)
            i = i + 1
            GridAbsent.Rows = GridAbsent.Rows + 1
            mRec.MoveNext
        Loop
    End If
    mRec.Close
    'GridAbsent.WordWrap = True
    'GridAbsent.RowHeight(0) = 500
    GridAbsent.WordWrap = True
    GridAbsent.RowHeight(0) = 500
    GridAbsent.ColWidth(0) = 0
    GridAbsent.ColWidth(1) = 800
    GridAbsent.ColWidth(2) = 800
    GridAbsent.ColWidth(3) = 1200
    GridAbsent.ColWidth(4) = 1000
    GridAbsent.ColWidth(5) = 1000
    GridAbsent.ColWidth(6) = 1000
    GridAbsent.ColWidth(7) = 800
    GridAbsent.ColWidth(8) = 900
    GridAbsent.ColWidth(9) = 900
    GridAbsent.TextMatrix(i, 4) = Val(mNosReq)
    GridAbsent.TextMatrix(i, 5) = Val(mNosEmp)
    GridAbsent.TextMatrix(i, 6) = Val(mNosPend)
    GridAbsent.TextMatrix(i, 7) = Val(mNosPresent)
    GridAbsent.TextMatrix(i, 8) = Val(mNosAbsent)
    GridAbsent.TextMatrix(i, 9) = Val(mNosLeave)
                For j = 1 To 9
                    GridAbsent.Row = i
                    GridAbsent.Col = j
                    GridAbsent.CellBackColor = &HDAF3CF 'light green
                    GridAbsent.CellFontBold = True
                Next
    
    i = GridAbsent.Rows
    GridAbsent.Rows = GridAbsent.Rows + 1
    
    GridAbsent.TextMatrix(i, 1) = "Grand Total "
    GridAbsent.TextMatrix(i, 4) = Val(mTotNosReq)
    GridAbsent.TextMatrix(i, 5) = Val(mTotNosEmp)
    GridAbsent.TextMatrix(i, 6) = Val(mtotNosPend)
    GridAbsent.TextMatrix(i, 7) = Val(mTotnosPresent)
    GridAbsent.TextMatrix(i, 8) = Val(mTotNosAbsent)
    GridAbsent.TextMatrix(i, 9) = Val(mTotNosLeave)
            For j = 1 To 9
                    GridAbsent.Row = i
                    GridAbsent.Col = j
                    GridAbsent.CellBackColor = &H808000    'light green
                    GridAbsent.CellFontBold = True
                    GridAbsent.CellForeColor = vbWhite
            Next
            j = 1
    For i = 1 To GridAbsent.Cols - 1
        j = j + 1000
    Next
    GridAbsent.Width = j
   '8 hrs
   
   Label1.Caption = "12 Hours Workers Detail "
   Label4.Caption = "8 Hours Workers Detail "
   Label1.Visible = True
   Label4.Visible = True
   Label4.Left = Grid.Left
   Label1.Left = GridAbsent.Left
 Command2.Left = Label1.Width + Command1.Width
   mStr = " Select Crewsize.plant,Crewsize.Shift, " _
        & " Crewsize.Post, " _
        & " sum(Crewsize.Noofworkers) as NosWorker,Sum(isnull(Total,0)) as Total," _
        & " sum(Isnull(TempDataAtten.Present,0)) as Present, " _
        & " sum(Case When Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0)<0 then 0 Else  Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0) End) as Absent, " _
        & " sum(Isnull(TempDataAtten.Leave,0)) as Leave from Crewsize " _
        & " Left outer join Tempdataatten On CrewSize.Plant = TempDataAtten.Location " _
        & " And  Crewsize.Division = TempDataAtten.Division And CrewSize.Section = TempDataAtten.Section and " _
        & " Crewsize.Post = Tempdataatten.Post And Crewsize.Shift = Tempdataatten.Shift Where  Crewsize.Shift in ('1st','2nd','Gen','3rd') " _
        & " Group By CrewSize.Plant,Crewsize.Shift,Crewsize.Post Order By  Crewsize.Plant,Crewsize.Shift"
    
   ' Dim mRec As New ADODB.Recordset
    mRec.Open mStr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
    Grid.Rows = 2
    Grid.Cols = 10
    'Dim i As Integer
    i = 0
    Grid.TextMatrix(i, 1) = "Location "
    Grid.TextMatrix(i, 2) = "Shift "
    Grid.TextMatrix(i, 3) = "Post "
    Grid.TextMatrix(i, 4) = "Req. Emp. "
    Grid.TextMatrix(i, 5) = "Total emp. "
    Grid.TextMatrix(i, 6) = "Pending / Excess "
    Grid.TextMatrix(i, 7) = "Present "
    Grid.TextMatrix(i, 8) = "Absent "
    Grid.TextMatrix(i, 9) = "Leave "
    
    mNosReq = 0: mNosEmp = 0: mNosPend = 0
    mTotNosReq = 0: mTotNosEmp = 0: mtotNosPend = 0
    mNosPresent = 0: mNosAbsent = 0: mNosLeave = 0
    mTotnosPresent = 0: mTotNosAbsent = 0: mTotNosLeave = 0
    i = 1
    mPlant = ""
    'Dim j As Integer
    If mRec.EOF <> True Then
        Do While mRec.EOF <> True
            If mPlant <> "" And mPlant <> IIf(IsNull(mRec!Plant) = True, "", mRec!Plant) Then
                Grid.TextMatrix(i, 4) = Val(mNosReq)
                Grid.TextMatrix(i, 5) = Val(mNosEmp)
                Grid.TextMatrix(i, 6) = Val(mNosPend)
                Grid.TextMatrix(i, 7) = Val(mNosPresent)
                Grid.TextMatrix(i, 8) = Val(mNosAbsent)
                Grid.TextMatrix(i, 9) = Val(mNosLeave)
                For j = 1 To 9
                    Grid.Row = i
                    Grid.Col = j
                    Grid.CellBackColor = &HDAF3CF 'light green
                    Grid.CellFontBold = True
                Next
                i = i + 1
                Grid.Rows = Grid.Rows + 1
                Grid.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                Grid.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                Grid.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                Grid.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                Grid.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                Grid.TextMatrix(i, 6) = Val(Grid.TextMatrix(i, 4)) - Val(Grid.TextMatrix(i, 5))
                
                Grid.TextMatrix(i, 7) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                
                Grid.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, "", mRec.Fields(6))
                Grid.TextMatrix(i, 9) = IIf(IsNull(mRec.Fields(7)) = True, 0, mRec.Fields(7))
                
                
                mNosReq = IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mNosPresent = IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mNosPend = Val(Grid.TextMatrix(i, 6))
                
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(Grid.TextMatrix(i, 6))
                
            Else
                Grid.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                Grid.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                Grid.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                Grid.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                Grid.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                Grid.TextMatrix(i, 6) = Val(Grid.TextMatrix(i, 4)) - Val(Grid.TextMatrix(i, 5))
                
                Grid.TextMatrix(i, 7) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                
                Grid.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, "", mRec.Fields(6))
                Grid.TextMatrix(i, 9) = IIf(IsNull(mRec.Fields(7)) = True, 0, mRec.Fields(7))
                
                mNosReq = mNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = mNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = mNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = mNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                
                mNosPresent = mNosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                
                mNosPend = mNosPend + Val(Grid.TextMatrix(i, 6))
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(Grid.TextMatrix(i, 6))
            End If
            mPlant = IIf(IsNull(mRec!Plant) = True, "", mRec!Plant)
            i = i + 1
            Grid.Rows = Grid.Rows + 1
            mRec.MoveNext
        Loop
    End If
    mRec.Close
    'Grid.WordWrap = True
    'Grid.RowHeight(0) = 500
    Grid.WordWrap = True
    Grid.RowHeight(0) = 500
    Grid.ColWidth(0) = 0
    Grid.ColWidth(1) = 800
    Grid.ColWidth(2) = 800
    Grid.ColWidth(3) = 1200
    Grid.ColWidth(4) = 1000
    Grid.ColWidth(5) = 1000
    Grid.ColWidth(6) = 1000
    Grid.ColWidth(7) = 800
    Grid.ColWidth(8) = 900
    Grid.ColWidth(9) = 900
    Grid.TextMatrix(i, 4) = Val(mNosReq)
    Grid.TextMatrix(i, 5) = Val(mNosEmp)
    Grid.TextMatrix(i, 6) = Val(mNosPend)
    Grid.TextMatrix(i, 7) = Val(mNosPresent)
    Grid.TextMatrix(i, 8) = Val(mNosAbsent)
    Grid.TextMatrix(i, 9) = Val(mNosLeave)
                For j = 1 To 9
                    Grid.Row = i
                    Grid.Col = j
                    Grid.CellBackColor = &HDAF3CF 'light green
                    Grid.CellFontBold = True
                Next
    
    i = Grid.Rows
    Grid.Rows = Grid.Rows + 1
    
    Grid.TextMatrix(i, 1) = "Grand Total "
    Grid.TextMatrix(i, 4) = Val(mTotNosReq)
    Grid.TextMatrix(i, 5) = Val(mTotNosEmp)
    Grid.TextMatrix(i, 6) = Val(mtotNosPend)
    Grid.TextMatrix(i, 7) = Val(mTotnosPresent)
    Grid.TextMatrix(i, 8) = Val(mTotNosAbsent)
    Grid.TextMatrix(i, 9) = Val(mTotNosLeave)
            For j = 1 To 9
                    Grid.Row = i
                    Grid.Col = j
                    Grid.CellBackColor = &H808000    'light green
                    Grid.CellFontBold = True
                    Grid.CellForeColor = vbWhite
            Next
            j = 1
    For i = 1 To Grid.Cols - 1
        j = j + 1000
    Next
    Grid.Width = j
   
   
End Sub

Private Sub Command4_Click()
GridAbsent.Clear
GridSumm.Visible = False
    If FindValue("Select Name from Sysobjects where Name='TempDataAtten'") <> "" Then
        Xmain.gsDbDbf.Execute "Drop Table TempDataAtten "
    End If
    
    If FindValue("Select Name from Sysobjects where Name='TempDataAtten1'") <> "" Then
        Xmain.gsDbDbf.Execute "Drop Table TempDataAtten1 "
    End If
  
  FrmDashBoard.StatusBar1.SimpleText = "Sectionwise Absent Sr. Helper"
  
   mStr = " Select * into TempDataAtten1 from (Select Count(isnull(employee.empid,0)) as Total, F007 as Location,Dept.Name as Department,F002 as Division,Shift.Name as Shift," _
        & " f003 as dydivision,f004 as Section,Post.name as post,isnull((select Count(*) From Inoutdetails I Where " _
        & " I.empid = employee.Empid And Convert(varchar(10),ADate,103) = convert(varchar(10),getDate()-1,103)  And " _
        & " I.Intime <>'1900-01-01 00:00:00.000'),0) as Present, " _
        & " Count(Isnull(Employee.Empid,0))-isnull((select Count(*) From Inoutdetails I Where " _
        & " I.empid = employee.Empid And Convert(varchar(10),ADate,103) = convert(varchar(10),getDate()-1,103)  And " _
        & " I.Intime <>'1900-01-01 00:00:00.000'),0) as Absent, " _
        & " isnull((select distinct Count(empid)  from leaveappl where  Convert(nvarchar(11), getdate()-1, 113)" _
        & " between LeaveAppl.FromDt  And LeaveAppl.todt and empid =employee.empid),0) as Leave    from  employee " _
        & " inner join Addon@E on Employee.empid = addon@e.code " _
        & " inner join post on post.code = employee.postno inner join dept on dept.code = employee.Deptno " _
        & "  Inner Join Shift  On  Shift.Code = Employee.Shift " _
        & "  Where  Employee.Status ='W' And Post.Name ='SR. Helper' " _
        & " Group By Employee.Empid,F007,Dept.Name,F002,f003,f004,Post.name,Shift.name " _
        & "   ) as a "
    
    
    Label1.Caption = "Sr. Helper Absent Report"
    Grid.Visible = False
    Label4.Visible = False
    Xmain.gsDbDbf.Execute mStr
    
    mStr = "Select * into TempDataAtten from (Select Location,Department,Division,Shift,Dydivision,Section,post," _
        & " Sum(Total) as Total,Sum(Present) as Present,Sum(Absent) as Absent,Sum(Leave) as Leave from tempdataatten1 " _
        & " Group by Location,Department,Division,Shift,Dydivision,Section,post) as a "
    
    Xmain.gsDbDbf.Execute mStr
    
    
    mStr = " Select Crewsize.plant,Crewsize.Shift, " _
        & " Crewsize.Section, " _
        & " sum(Crewsize.Noofworkers) as NosWorker,Sum(isnull(Total,0)) as Total," _
        & " sum(Isnull(TempDataAtten.Present,0)) as Present, " _
        & " sum(Case When Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0)<0 then 0 Else  Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0) End) as Absent, " _
        & " sum(Isnull(TempDataAtten.Leave,0)) as Leave from Crewsize " _
        & " Left outer join Tempdataatten On CrewSize.Plant = TempDataAtten.Location " _
        & " And  Crewsize.Division = TempDataAtten.Division And CrewSize.Section = TempDataAtten.Section and " _
        & " Crewsize.Post = Tempdataatten.Post And Crewsize.Shift = Tempdataatten.Shift where crewsize.post ='Sr. Helper' " _
        & " Group By CrewSize.Plant,Crewsize.Shift,Crewsize.Post,Crewsize.Section having sum(Case When Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0)<0 then 0 Else  Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0) End)<>0 Order By  Crewsize.Plant,Crewsize.Shift,Crewsize.Section"
    Dim mRec As New ADODB.Recordset
    mRec.Open mStr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
    GridAbsent.Rows = 2
    GridAbsent.Cols = 10
    Dim i As Integer
    i = 0
    GridAbsent.TextMatrix(i, 1) = "Location"
    GridAbsent.TextMatrix(i, 2) = "Shift "
    GridAbsent.TextMatrix(i, 3) = "Section "
    GridAbsent.TextMatrix(i, 4) = "Req. Emp. "
    GridAbsent.TextMatrix(i, 5) = "Total emp. "
    GridAbsent.TextMatrix(i, 6) = "Pending / Excess "
    GridAbsent.TextMatrix(i, 7) = "Present "
    GridAbsent.TextMatrix(i, 8) = "Absent "
    GridAbsent.TextMatrix(i, 9) = "Leave "
    
    Dim mNosReq As Double, mNosEmp As Double, mNosPend As Double
    Dim mTotNosReq As Double, mTotNosEmp As Double, mtotNosPend As Double
    Dim mNosPresent As Double, mNosAbsent As Double, mNosLeave As Double
    Dim mTotnosPresent As Double, mTotNosAbsent As Double, mTotNosLeave As Double
    i = 1
    Dim mPlant As String
    Dim j As Integer
    If mRec.EOF <> True Then
        Do While mRec.EOF <> True
            If mPlant <> "" And mPlant <> IIf(IsNull(mRec!Plant) = True, "", mRec!Plant) Then
                GridAbsent.TextMatrix(i, 4) = Val(mNosReq)
                GridAbsent.TextMatrix(i, 5) = Val(mNosEmp)
                GridAbsent.TextMatrix(i, 6) = Val(mNosPend)
                GridAbsent.TextMatrix(i, 7) = Val(mNosPresent)
                GridAbsent.TextMatrix(i, 8) = Val(mNosAbsent)
                GridAbsent.TextMatrix(i, 9) = Val(mNosLeave)
                For j = 1 To 9
                    GridAbsent.Row = i
                    GridAbsent.Col = j
                    GridAbsent.CellBackColor = &HDAF3CF 'light green
                    GridAbsent.CellFontBold = True
                Next
                i = i + 1
                GridAbsent.Rows = GridAbsent.Rows + 1
                GridAbsent.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                GridAbsent.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                GridAbsent.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                GridAbsent.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                GridAbsent.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                GridAbsent.TextMatrix(i, 6) = Val(GridAbsent.TextMatrix(i, 4)) - Val(GridAbsent.TextMatrix(i, 5))
                
                GridAbsent.TextMatrix(i, 7) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                
                GridAbsent.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, "", mRec.Fields(6))
                GridAbsent.TextMatrix(i, 9) = IIf(IsNull(mRec.Fields(7)) = True, 0, mRec.Fields(7))
                
                
                mNosReq = IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mNosPresent = IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mNosPend = Val(GridAbsent.TextMatrix(i, 6))
                
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(GridAbsent.TextMatrix(i, 6))
                
            Else
                GridAbsent.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                GridAbsent.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                GridAbsent.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                GridAbsent.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                GridAbsent.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                GridAbsent.TextMatrix(i, 6) = Val(GridAbsent.TextMatrix(i, 4)) - Val(GridAbsent.TextMatrix(i, 5))
                
                GridAbsent.TextMatrix(i, 7) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                
                GridAbsent.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, "", mRec.Fields(6))
                GridAbsent.TextMatrix(i, 9) = IIf(IsNull(mRec.Fields(7)) = True, 0, mRec.Fields(7))
                
                mNosReq = mNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = mNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = mNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = mNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                
                mNosPresent = mNosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                
                mNosPend = mNosPend + Val(GridAbsent.TextMatrix(i, 6))
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(GridAbsent.TextMatrix(i, 6))
            End If
            mPlant = IIf(IsNull(mRec!Plant) = True, "", mRec!Plant)
            i = i + 1
            GridAbsent.Rows = GridAbsent.Rows + 1
            mRec.MoveNext
        Loop
    End If
    mRec.Close
    'GridAbsent.WordWrap = True
    'GridAbsent.RowHeight(0) = 500
    GridAbsent.WordWrap = True
    GridAbsent.RowHeight(0) = 500
    GridAbsent.ColWidth(0) = 0
    GridAbsent.ColWidth(1) = 800
    GridAbsent.ColWidth(2) = 800
    GridAbsent.ColWidth(3) = 1200
    GridAbsent.ColWidth(4) = 0
    GridAbsent.ColWidth(5) = 0
    GridAbsent.ColWidth(6) = 0
    GridAbsent.ColWidth(7) = 0
    GridAbsent.ColWidth(8) = 900
    GridAbsent.ColWidth(9) = 0
    
   
    
    
    GridAbsent.TextMatrix(i, 4) = Val(mNosReq)
    GridAbsent.TextMatrix(i, 5) = Val(mNosEmp)
    GridAbsent.TextMatrix(i, 6) = Val(mNosPend)
    GridAbsent.TextMatrix(i, 7) = Val(mNosPresent)
    GridAbsent.TextMatrix(i, 8) = Val(mNosAbsent)
    GridAbsent.TextMatrix(i, 9) = Val(mNosLeave)
                For j = 1 To 9
                    GridAbsent.Row = i
                    GridAbsent.Col = j
                    GridAbsent.CellBackColor = &HDAF3CF 'light green
                    GridAbsent.CellFontBold = True
                Next
    
    i = GridAbsent.Rows
    GridAbsent.Rows = GridAbsent.Rows + 1
    
    GridAbsent.TextMatrix(i, 1) = "Grand Total "
    GridAbsent.TextMatrix(i, 4) = Val(mTotNosReq)
    GridAbsent.TextMatrix(i, 5) = Val(mTotNosEmp)
    GridAbsent.TextMatrix(i, 6) = Val(mtotNosPend)
    GridAbsent.TextMatrix(i, 7) = Val(mTotnosPresent)
    GridAbsent.TextMatrix(i, 8) = Val(mTotNosAbsent)
    GridAbsent.TextMatrix(i, 9) = Val(mTotNosLeave)
            For j = 1 To 9
                    GridAbsent.Row = i
                    GridAbsent.Col = j
                    GridAbsent.CellBackColor = &H808000    'light green
                    GridAbsent.CellFontBold = True
                    GridAbsent.CellForeColor = vbWhite
            Next
            j = 1
    For i = 1 To GridAbsent.Cols - 1
        j = j + 1000
    Next
    GridAbsent.Width = j
    
    
End Sub

Private Sub Command5_Click()
    GridAbsent.Clear
    GridSumm.Visible = False
    FrmDashBoard.StatusBar1.SimpleText = "Sectionwise Absent Foreman"
    If FindValue("Select Name from Sysobjects where Name='TempDataAtten'") <> "" Then
        Xmain.gsDbDbf.Execute "Drop Table TempDataAtten "
    End If
    
    If FindValue("Select Name from Sysobjects where Name='TempDataAtten1'") <> "" Then
        Xmain.gsDbDbf.Execute "Drop Table TempDataAtten1 "
    End If
  
   mStr = " Select * into TempDataAtten1 from (Select Count(isnull(employee.empid,0)) as Total, F007 as Location,Dept.Name as Department,F002 as Division,Shift.Name as Shift," _
        & " f003 as dydivision,f004 as Section,Post.name as post,isnull((select Count(*) From Inoutdetails I Where " _
        & " I.empid = employee.Empid And Convert(varchar(10),ADate,103) = convert(varchar(10),getDate()-1,103)  And " _
        & " I.Intime <>'1900-01-01 00:00:00.000'),0) as Present, " _
        & " Count(Isnull(Employee.Empid,0))-isnull((select Count(*) From Inoutdetails I Where " _
        & " I.empid = employee.Empid And Convert(varchar(10),ADate,103) = convert(varchar(10),getDate()-1,103)  And " _
        & " I.Intime <>'1900-01-01 00:00:00.000'),0) as Absent, " _
        & " isnull((select distinct Count(empid)  from leaveappl where  Convert(nvarchar(11), getdate()-1, 113)" _
        & " between LeaveAppl.FromDt  And LeaveAppl.todt and empid =employee.empid),0) as Leave    from  employee " _
        & " inner join Addon@E on Employee.empid = addon@e.code " _
        & " inner join post on post.code = employee.postno inner join dept on dept.code = employee.Deptno " _
        & "  Inner Join Shift  On  Shift.Code = Employee.Shift " _
        & "  Where  Employee.Status ='W' And Post.Name ='Foreman' " _
        & " Group By Employee.Empid,F007,Dept.Name,F002,f003,f004,Post.name,Shift.name " _
        & "   ) as a "
    
    
    Label1.Caption = "Foreman Absent Report"
    Grid.Visible = False
    Label4.Visible = False
    Xmain.gsDbDbf.Execute mStr
    
    mStr = "Select * into TempDataAtten from (Select Location,Department,Division,Shift,Dydivision,Section,post," _
        & " Sum(Total) as Total,Sum(Present) as Present,Sum(Absent) as Absent,Sum(Leave) as Leave from tempdataatten1 " _
        & " Group by Location,Department,Division,Shift,Dydivision,Section,post) as a "
    
    Xmain.gsDbDbf.Execute mStr
    
    
    mStr = " Select Crewsize.plant,Crewsize.Shift, " _
        & " Crewsize.Section, " _
        & " sum(Crewsize.Noofworkers) as NosWorker,Sum(isnull(Total,0)) as Total," _
        & " sum(Isnull(TempDataAtten.Present,0)) as Present, " _
        & " sum(Case When Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0)<0 then 0 Else  Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0) End) as Absent, " _
        & " sum(Isnull(TempDataAtten.Leave,0)) as Leave from Crewsize " _
        & " Left outer join Tempdataatten On CrewSize.Plant = TempDataAtten.Location " _
        & " And  Crewsize.Division = TempDataAtten.Division And CrewSize.Section = TempDataAtten.Section and " _
        & " Crewsize.Post = Tempdataatten.Post And Crewsize.Shift = Tempdataatten.Shift where crewsize.post ='Foreman' " _
        & " Group By CrewSize.Plant,Crewsize.Shift,Crewsize.Post,Crewsize.Section having sum(Case When Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0)<0 then 0 Else  Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0) End) <>0 Order By  Crewsize.Plant,Crewsize.Shift,Crewsize.Section"
    Dim mRec As New ADODB.Recordset
    mRec.Open mStr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
    GridAbsent.Rows = 2
    GridAbsent.Cols = 10
    Dim i As Integer
    i = 0
    GridAbsent.TextMatrix(i, 1) = "Location"
    GridAbsent.TextMatrix(i, 2) = "Shift "
    GridAbsent.TextMatrix(i, 3) = "Section "
    GridAbsent.TextMatrix(i, 4) = "Req. Emp. "
    GridAbsent.TextMatrix(i, 5) = "Total emp. "
    GridAbsent.TextMatrix(i, 6) = "Pending / Excess "
    GridAbsent.TextMatrix(i, 7) = "Present "
    GridAbsent.TextMatrix(i, 8) = "Absent "
    GridAbsent.TextMatrix(i, 9) = "Leave "
    
    Dim mNosReq As Double, mNosEmp As Double, mNosPend As Double
    Dim mTotNosReq As Double, mTotNosEmp As Double, mtotNosPend As Double
    Dim mNosPresent As Double, mNosAbsent As Double, mNosLeave As Double
    Dim mTotnosPresent As Double, mTotNosAbsent As Double, mTotNosLeave As Double
    i = 1
    Dim mPlant As String
    Dim j As Integer
    If mRec.EOF <> True Then
        Do While mRec.EOF <> True
            If mPlant <> "" And mPlant <> IIf(IsNull(mRec!Plant) = True, "", mRec!Plant) Then
                GridAbsent.TextMatrix(i, 4) = Val(mNosReq)
                GridAbsent.TextMatrix(i, 5) = Val(mNosEmp)
                GridAbsent.TextMatrix(i, 6) = Val(mNosPend)
                GridAbsent.TextMatrix(i, 7) = Val(mNosPresent)
                GridAbsent.TextMatrix(i, 8) = Val(mNosAbsent)
                GridAbsent.TextMatrix(i, 9) = Val(mNosLeave)
                For j = 1 To 9
                    GridAbsent.Row = i
                    GridAbsent.Col = j
                    GridAbsent.CellBackColor = &HDAF3CF 'light green
                    GridAbsent.CellFontBold = True
                Next
                i = i + 1
                GridAbsent.Rows = GridAbsent.Rows + 1
                GridAbsent.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                GridAbsent.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                GridAbsent.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                GridAbsent.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                GridAbsent.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                GridAbsent.TextMatrix(i, 6) = Val(GridAbsent.TextMatrix(i, 4)) - Val(GridAbsent.TextMatrix(i, 5))
                
                GridAbsent.TextMatrix(i, 7) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                
                GridAbsent.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, "", mRec.Fields(6))
                GridAbsent.TextMatrix(i, 9) = IIf(IsNull(mRec.Fields(7)) = True, 0, mRec.Fields(7))
                
                
                mNosReq = IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mNosPresent = IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mNosPend = Val(GridAbsent.TextMatrix(i, 6))
                
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(GridAbsent.TextMatrix(i, 6))
                
            Else
                GridAbsent.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                GridAbsent.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                GridAbsent.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                GridAbsent.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                GridAbsent.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                GridAbsent.TextMatrix(i, 6) = Val(GridAbsent.TextMatrix(i, 4)) - Val(GridAbsent.TextMatrix(i, 5))
                
                GridAbsent.TextMatrix(i, 7) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                
                GridAbsent.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, "", mRec.Fields(6))
                GridAbsent.TextMatrix(i, 9) = IIf(IsNull(mRec.Fields(7)) = True, 0, mRec.Fields(7))
                
                mNosReq = mNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = mNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = mNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = mNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                
                mNosPresent = mNosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                
                mNosPend = mNosPend + Val(GridAbsent.TextMatrix(i, 6))
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(GridAbsent.TextMatrix(i, 6))
            End If
            mPlant = IIf(IsNull(mRec!Plant) = True, "", mRec!Plant)
            i = i + 1
            GridAbsent.Rows = GridAbsent.Rows + 1
            mRec.MoveNext
        Loop
    End If
    mRec.Close
    'GridAbsent.WordWrap = True
    'GridAbsent.RowHeight(0) = 500
    GridAbsent.WordWrap = True
    GridAbsent.RowHeight(0) = 500
    GridAbsent.ColWidth(0) = 0
    GridAbsent.ColWidth(1) = 800
    GridAbsent.ColWidth(2) = 800
    GridAbsent.ColWidth(3) = 1200
    GridAbsent.ColWidth(4) = 0
    GridAbsent.ColWidth(5) = 0
    GridAbsent.ColWidth(6) = 0
    GridAbsent.ColWidth(7) = 0
    GridAbsent.ColWidth(8) = 900
    GridAbsent.ColWidth(9) = 0
    GridAbsent.TextMatrix(i, 4) = Val(mNosReq)
    GridAbsent.TextMatrix(i, 5) = Val(mNosEmp)
    GridAbsent.TextMatrix(i, 6) = Val(mNosPend)
    GridAbsent.TextMatrix(i, 7) = Val(mNosPresent)
    GridAbsent.TextMatrix(i, 8) = Val(mNosAbsent)
    GridAbsent.TextMatrix(i, 9) = Val(mNosLeave)
                For j = 1 To 9
                    GridAbsent.Row = i
                    GridAbsent.Col = j
                    GridAbsent.CellBackColor = &HDAF3CF 'light green
                    GridAbsent.CellFontBold = True
                Next
    
    i = GridAbsent.Rows
    GridAbsent.Rows = GridAbsent.Rows + 1
    
    GridAbsent.TextMatrix(i, 1) = "Grand Total "
    GridAbsent.TextMatrix(i, 4) = Val(mTotNosReq)
    GridAbsent.TextMatrix(i, 5) = Val(mTotNosEmp)
    GridAbsent.TextMatrix(i, 6) = Val(mtotNosPend)
    GridAbsent.TextMatrix(i, 7) = Val(mTotnosPresent)
    GridAbsent.TextMatrix(i, 8) = Val(mTotNosAbsent)
    GridAbsent.TextMatrix(i, 9) = Val(mTotNosLeave)
            For j = 1 To 9
                    GridAbsent.Row = i
                    GridAbsent.Col = j
                    GridAbsent.CellBackColor = &H808000    'light green
                    GridAbsent.CellFontBold = True
                    GridAbsent.CellForeColor = vbWhite
            Next
            j = 1
    For i = 1 To GridAbsent.Cols - 1
        j = j + 1000
    Next
    GridAbsent.Width = j
    
    

End Sub

Private Sub Command6_Click()
    FrmDashBoard.StatusBar1.SimpleText = "LG - 75 Report "
    GridAbsent.Clear
    GridSumm.Visible = False
    Grid.Clear
    Grid.Visible = True
    If FindValue("Select Name from Sysobjects where Name='TempDataAtten'") <> "" Then
        Xmain.gsDbDbf.Execute "Drop Table TempDataAtten "
    End If
    
    If FindValue("Select Name from Sysobjects where Name='TempDataAtten1'") <> "" Then
        Xmain.gsDbDbf.Execute "Drop Table TempDataAtten1 "
    End If
  
   mStr = " Select * into TempDataAtten1 from (Select Count(isnull(employee.empid,0)) as Total, F007 as Location,Dept.Name as Department,F002 as Division,Shift.Name as Shift," _
        & " f003 as dydivision,f004 as Section,Post.name as post,isnull((select Count(*) From Inoutdetails I Where " _
        & " I.empid = employee.Empid And Convert(varchar(10),ADate,103) = convert(varchar(10),getDate()-1,103)  And " _
        & " I.Intime <>'1900-01-01 00:00:00.000'),0) as Present, " _
        & " Count(Isnull(Employee.Empid,0))-isnull((select Count(*) From Inoutdetails I Where " _
        & " I.empid = employee.Empid And Convert(varchar(10),ADate,103) = convert(varchar(10),getDate()-1,103)  And " _
        & " I.Intime <>'1900-01-01 00:00:00.000'),0) as Absent, " _
        & " isnull((select distinct Count(empid)  from leaveappl where  Convert(nvarchar(11), getdate()-1, 113)" _
        & " between LeaveAppl.FromDt  And LeaveAppl.todt and empid =employee.empid),0) as Leave    from  employee " _
        & " inner join Addon@E on Employee.empid = addon@e.code " _
        & " inner join post on post.code = employee.postno inner join dept on dept.code = employee.Deptno " _
        & "  Inner Join Shift  On  Shift.Code = Employee.Shift " _
        & "  Where  Employee.Status ='W' And F004 in ('LG - 75') " _
        & " Group By Employee.Empid,F007,Dept.Name,F002,f003,f004,Post.name,Shift.name " _
        & "   ) as a "
    
    
    Xmain.gsDbDbf.Execute mStr
    
    mStr = "Select * into TempDataAtten from (Select Location,Department,Division,Shift,Dydivision,Section,post," _
        & " Sum(Total) as Total,Sum(Present) as Present,Sum(Absent) as Absent,Sum(Leave) as Leave from tempdataatten1 " _
        & " Group by Location,Department,Division,Shift,Dydivision,Section,post) as a "
    
    Xmain.gsDbDbf.Execute mStr
    
    
    mStr = " Select Crewsize.plant,Crewsize.Shift, " _
        & " Crewsize.Post, " _
        & " sum(Crewsize.Noofworkers) as NosWorker,Sum(isnull(Total,0)) as Total," _
        & " sum(Isnull(TempDataAtten.Present,0)) as Present, " _
        & " sum(Case When Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0)<0 then 0 Else  Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0) End) as Absent, " _
        & " sum(Isnull(TempDataAtten.Leave,0)) as Leave from Crewsize " _
        & " Left outer join Tempdataatten On CrewSize.Plant = TempDataAtten.Location " _
        & " And  Crewsize.Division = TempDataAtten.Division And CrewSize.Section = TempDataAtten.Section and " _
        & " Crewsize.Post = Tempdataatten.Post And Crewsize.Shift = Tempdataatten.Shift Where CrewSize.Section in ('LG - 75') " _
        & " Group By CrewSize.Plant,Crewsize.Shift,Crewsize.Post Order By  Crewsize.Plant,Crewsize.Shift"
    Dim mRec As New ADODB.Recordset
    mRec.Open mStr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
    GridAbsent.Rows = 2
    GridAbsent.Cols = 10
    Dim i As Integer
    i = 0
    GridAbsent.TextMatrix(i, 1) = "Location absent"
    GridAbsent.TextMatrix(i, 2) = "Shift "
    GridAbsent.TextMatrix(i, 3) = "Post "
    GridAbsent.TextMatrix(i, 4) = "Req. Emp. "
    GridAbsent.TextMatrix(i, 5) = "Total emp. "
    GridAbsent.TextMatrix(i, 6) = "Pending / Excess "
    GridAbsent.TextMatrix(i, 7) = "Present "
    GridAbsent.TextMatrix(i, 8) = "Absent "
    GridAbsent.TextMatrix(i, 9) = "Leave "
    
    Dim mNosReq As Double, mNosEmp As Double, mNosPend As Double
    Dim mTotNosReq As Double, mTotNosEmp As Double, mtotNosPend As Double
    Dim mNosPresent As Double, mNosAbsent As Double, mNosLeave As Double
    Dim mTotnosPresent As Double, mTotNosAbsent As Double, mTotNosLeave As Double
    i = 1
    Dim mPlant As String
    Dim j As Integer
    If mRec.EOF <> True Then
        Do While mRec.EOF <> True
            If mPlant <> "" And mPlant <> IIf(IsNull(mRec!Plant) = True, "", mRec!Plant) Then
                GridAbsent.TextMatrix(i, 4) = Val(mNosReq)
                GridAbsent.TextMatrix(i, 5) = Val(mNosEmp)
                GridAbsent.TextMatrix(i, 6) = Val(mNosPend)
                GridAbsent.TextMatrix(i, 7) = Val(mNosPresent)
                GridAbsent.TextMatrix(i, 8) = Val(mNosAbsent)
                GridAbsent.TextMatrix(i, 9) = Val(mNosLeave)
                For j = 1 To 9
                    GridAbsent.Row = i
                    GridAbsent.Col = j
                    GridAbsent.CellBackColor = &HDAF3CF 'light green
                    GridAbsent.CellFontBold = True
                Next
                i = i + 1
                GridAbsent.Rows = GridAbsent.Rows + 1
                GridAbsent.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                GridAbsent.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                GridAbsent.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                GridAbsent.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                GridAbsent.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                GridAbsent.TextMatrix(i, 6) = Val(GridAbsent.TextMatrix(i, 4)) - Val(GridAbsent.TextMatrix(i, 5))
                
                GridAbsent.TextMatrix(i, 7) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                
                GridAbsent.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, "", mRec.Fields(6))
                GridAbsent.TextMatrix(i, 9) = IIf(IsNull(mRec.Fields(7)) = True, 0, mRec.Fields(7))
                
                
                mNosReq = IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mNosPresent = IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mNosPend = Val(GridAbsent.TextMatrix(i, 6))
                
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(GridAbsent.TextMatrix(i, 6))
                
            Else
                GridAbsent.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                GridAbsent.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                GridAbsent.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                GridAbsent.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                GridAbsent.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                GridAbsent.TextMatrix(i, 6) = Val(GridAbsent.TextMatrix(i, 4)) - Val(GridAbsent.TextMatrix(i, 5))
                
                GridAbsent.TextMatrix(i, 7) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                
                GridAbsent.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, "", mRec.Fields(6))
                GridAbsent.TextMatrix(i, 9) = IIf(IsNull(mRec.Fields(7)) = True, 0, mRec.Fields(7))
                
                mNosReq = mNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = mNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = mNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = mNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                
                mNosPresent = mNosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                
                mNosPend = mNosPend + Val(GridAbsent.TextMatrix(i, 6))
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(GridAbsent.TextMatrix(i, 6))
            End If
            mPlant = IIf(IsNull(mRec!Plant) = True, "", mRec!Plant)
            i = i + 1
            GridAbsent.Rows = GridAbsent.Rows + 1
            mRec.MoveNext
        Loop
    End If
    mRec.Close
    'GridAbsent.WordWrap = True
    'GridAbsent.RowHeight(0) = 500
    GridAbsent.WordWrap = True
    GridAbsent.RowHeight(0) = 500
    GridAbsent.ColWidth(0) = 0
    GridAbsent.ColWidth(1) = 800
    GridAbsent.ColWidth(2) = 800
    GridAbsent.ColWidth(3) = 1200
    GridAbsent.ColWidth(4) = 1000
    GridAbsent.ColWidth(5) = 1000
    GridAbsent.ColWidth(6) = 1000
    GridAbsent.ColWidth(7) = 800
    GridAbsent.ColWidth(8) = 900
    GridAbsent.ColWidth(9) = 900
    GridAbsent.TextMatrix(i, 4) = Val(mNosReq)
    GridAbsent.TextMatrix(i, 5) = Val(mNosEmp)
    GridAbsent.TextMatrix(i, 6) = Val(mNosPend)
    GridAbsent.TextMatrix(i, 7) = Val(mNosPresent)
    GridAbsent.TextMatrix(i, 8) = Val(mNosAbsent)
    GridAbsent.TextMatrix(i, 9) = Val(mNosLeave)
                For j = 1 To 9
                    GridAbsent.Row = i
                    GridAbsent.Col = j
                    GridAbsent.CellBackColor = &HDAF3CF 'light green
                    GridAbsent.CellFontBold = True
                Next
    
    i = GridAbsent.Rows
    GridAbsent.Rows = GridAbsent.Rows + 1
    
    GridAbsent.TextMatrix(i, 1) = "Grand Total "
    GridAbsent.TextMatrix(i, 4) = Val(mTotNosReq)
    GridAbsent.TextMatrix(i, 5) = Val(mTotNosEmp)
    GridAbsent.TextMatrix(i, 6) = Val(mtotNosPend)
    GridAbsent.TextMatrix(i, 7) = Val(mTotnosPresent)
    GridAbsent.TextMatrix(i, 8) = Val(mTotNosAbsent)
    GridAbsent.TextMatrix(i, 9) = Val(mTotNosLeave)
            For j = 1 To 9
                    GridAbsent.Row = i
                    GridAbsent.Col = j
                    GridAbsent.CellBackColor = &H808000    'light green
                    GridAbsent.CellFontBold = True
                    GridAbsent.CellForeColor = vbWhite
            Next
            j = 1
    For i = 1 To GridAbsent.Cols - 1
        j = j + 1000
    Next
    GridAbsent.Width = j
    
    
    
    Grid.Left = GridAbsent.Width + Command1.Width + 500
    ''''Summary
    mStr = " Select Crewsize.plant, " _
        & " Crewsize.Post, " _
        & " sum(Crewsize.Noofworkers) as NosWorker,Sum(isnull(Total,0)) as Total," _
        & " sum(Isnull(TempDataAtten.Present,0)) as Present, " _
        & " sum(Case When Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0)<0 then 0 Else  Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0) End) as Absent, " _
        & " sum(Isnull(TempDataAtten.Leave,0)) as Leave from Crewsize " _
        & " Left outer join Tempdataatten On CrewSize.Plant = TempDataAtten.Location " _
        & " And  Crewsize.Division = TempDataAtten.Division And CrewSize.Section = TempDataAtten.Section and " _
        & " Crewsize.Post = Tempdataatten.Post And Crewsize.Shift = Tempdataatten.Shift Where Crewsize.Section in ('LG - 75')" _
        & " Group By CrewSize.Plant,Crewsize.Post Order By  Crewsize.Plant"
    'Dim mRec As New ADODB.Recordset
    mRec.Open mStr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
    
    Grid.Rows = 2
    Grid.Cols = 9
    'Dim i As Integer
    i = 0
    Grid.TextMatrix(i, 1) = "Location "
    Grid.TextMatrix(i, 2) = "Post "
    
    Grid.TextMatrix(i, 3) = "Req. Emp. "
    Grid.TextMatrix(i, 4) = "Total emp. "
    Grid.TextMatrix(i, 5) = "Pending / Excess "
    Grid.TextMatrix(i, 6) = "Present "
    Grid.TextMatrix(i, 7) = "Absent "
    Grid.TextMatrix(i, 8) = "Leave "
    
    mNosReq = 0: mNosEmp = 0: mNosPend = 0
    mTotNosReq = 0: mTotNosEmp = 0: mtotNosPend = 0
    mNosPresent = 0: mNosAbsent = 0: mNosLeave = 0
    mTotnosPresent = 0: mTotNosAbsent = 0: mTotNosLeave = 0
    i = 1
    'Dim mPlant As String
    'Dim j As Integer
    mPlant = ""
    If mRec.EOF <> True Then
        Do While mRec.EOF <> True
            If mPlant <> "" And mPlant <> IIf(IsNull(mRec!Plant) = True, "", mRec!Plant) Then
                Grid.TextMatrix(i, 3) = Val(mNosReq)
                Grid.TextMatrix(i, 4) = Val(mNosEmp)
                Grid.TextMatrix(i, 5) = Val(mNosPend)
                Grid.TextMatrix(i, 6) = Val(mNosPresent)
                Grid.TextMatrix(i, 7) = Val(mNosAbsent)
                Grid.TextMatrix(i, 8) = Val(mNosLeave)
                For j = 1 To 8
                    Grid.Row = i
                    Grid.Col = j
                    Grid.CellBackColor = &HDAF3CF 'light green
                    Grid.CellFontBold = True
                Next
                i = i + 1
                Grid.Rows = Grid.Rows + 1
                Grid.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                Grid.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                Grid.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                Grid.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                'Grid.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                Grid.TextMatrix(i, 5) = Val(Grid.TextMatrix(i, 3)) - Val(Grid.TextMatrix(i, 4))
                Grid.TextMatrix(i, 6) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                Grid.TextMatrix(i, 7) = IIf(IsNull(mRec.Fields(5)) = True, "", mRec.Fields(5))
                Grid.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, 0, mRec.Fields(6))
                
                mNosReq = IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mNosPresent = IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mNosPend = Val(Grid.TextMatrix(i, 5))
                
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(Grid.TextMatrix(i, 5))
                
            Else
                Grid.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                Grid.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                Grid.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                Grid.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                'Grid.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                Grid.TextMatrix(i, 5) = Val(Grid.TextMatrix(i, 3)) - Val(Grid.TextMatrix(i, 4))
                Grid.TextMatrix(i, 6) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                
                Grid.TextMatrix(i, 7) = IIf(IsNull(mRec.Fields(5)) = True, "", mRec.Fields(5))
                Grid.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, 0, mRec.Fields(6))
                
                mNosReq = mNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = mNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = mNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = mNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                
                mNosPresent = mNosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                
                mNosPend = mNosPend + Val(Grid.TextMatrix(i, 5))
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(Grid.TextMatrix(i, 5))
            End If
            mPlant = IIf(IsNull(mRec!Plant) = True, "", mRec!Plant)
            i = i + 1
            Grid.Rows = Grid.Rows + 1
            mRec.MoveNext
        Loop
    End If
    mRec.Close
    Grid.WordWrap = True
    Grid.RowHeight(0) = 500
    Grid.ColWidth(0) = 0
    Grid.ColWidth(1) = 800
    Grid.ColWidth(2) = 1200
    Grid.ColWidth(3) = 800
    Grid.ColWidth(4) = 1000
    Grid.ColWidth(5) = 1000
    Grid.ColWidth(6) = 1000
    Grid.ColWidth(7) = 800
    Grid.ColWidth(8) = 900
    Grid.TextMatrix(i, 3) = Val(mNosReq)
    Grid.TextMatrix(i, 4) = Val(mNosEmp)
    Grid.TextMatrix(i, 5) = Val(mNosPend)
    Grid.TextMatrix(i, 6) = Val(mNosPresent)
    Grid.TextMatrix(i, 7) = Val(mNosAbsent)
    Grid.TextMatrix(i, 8) = Val(mNosLeave)
                For j = 1 To 8
                    Grid.Row = i
                    Grid.Col = j
                    Grid.CellBackColor = &HDAF3CF 'light green
                    Grid.CellFontBold = True
                Next
    
    i = Grid.Rows
    Grid.Rows = Grid.Rows + 1
    
    Grid.TextMatrix(i, 1) = "Grand Total "
    Grid.TextMatrix(i, 3) = Val(mTotNosReq)
    Grid.TextMatrix(i, 4) = Val(mTotNosEmp)
    Grid.TextMatrix(i, 5) = Val(mtotNosPend)
    Grid.TextMatrix(i, 6) = Val(mTotnosPresent)
    Grid.TextMatrix(i, 7) = Val(mTotNosAbsent)
    Grid.TextMatrix(i, 8) = Val(mTotNosLeave)
            For j = 1 To 8
                    Grid.Row = i
                    Grid.Col = j
                    Grid.CellBackColor = &H808000    'light green
                    Grid.CellFontBold = True
                    Grid.CellForeColor = vbWhite
            Next
            j = 1
    For i = 1 To Grid.Cols - 1
        j = j + 1000
    Next
    Grid.Width = j
    Grid.Height = GridAbsent.Height
End Sub

Private Sub Command7_Click()
GridSumm.Visible = False
    FrmDashBoard.StatusBar1.SimpleText = "LG - 30 Report "
    GridAbsent.Clear
    Grid.Clear
    Grid.Visible = True
    If FindValue("Select Name from Sysobjects where Name='TempDataAtten'") <> "" Then
        Xmain.gsDbDbf.Execute "Drop Table TempDataAtten "
    End If
    
    If FindValue("Select Name from Sysobjects where Name='TempDataAtten1'") <> "" Then
        Xmain.gsDbDbf.Execute "Drop Table TempDataAtten1 "
    End If
  
   mStr = " Select * into TempDataAtten1 from (Select Count(isnull(employee.empid,0)) as Total, F007 as Location,Dept.Name as Department,F002 as Division,Shift.Name as Shift," _
        & " f003 as dydivision,f004 as Section,Post.name as post,isnull((select Count(*) From Inoutdetails I Where " _
        & " I.empid = employee.Empid And Convert(varchar(10),ADate,103) = convert(varchar(10),getDate()-1,103)  And " _
        & " I.Intime <>'1900-01-01 00:00:00.000'),0) as Present, " _
        & " Count(Isnull(Employee.Empid,0))-isnull((select Count(*) From Inoutdetails I Where " _
        & " I.empid = employee.Empid And Convert(varchar(10),ADate,103) = convert(varchar(10),getDate()-1,103)  And " _
        & " I.Intime <>'1900-01-01 00:00:00.000'),0) as Absent, " _
        & " isnull((select distinct Count(empid)  from leaveappl where  Convert(nvarchar(11), getdate()-1, 113)" _
        & " between LeaveAppl.FromDt  And LeaveAppl.todt and empid =employee.empid),0) as Leave    from  employee " _
        & " inner join Addon@E on Employee.empid = addon@e.code " _
        & " inner join post on post.code = employee.postno inner join dept on dept.code = employee.Deptno " _
        & "  Inner Join Shift  On  Shift.Code = Employee.Shift " _
        & "  Where  Employee.Status ='W' And F004 in ('LG - 30') " _
        & " Group By Employee.Empid,F007,Dept.Name,F002,f003,f004,Post.name,Shift.name " _
        & "   ) as a "
    
    
    Xmain.gsDbDbf.Execute mStr
    
    mStr = "Select * into TempDataAtten from (Select Location,Department,Division,Shift,Dydivision,Section,post," _
        & " Sum(Total) as Total,Sum(Present) as Present,Sum(Absent) as Absent,Sum(Leave) as Leave from tempdataatten1 " _
        & " Group by Location,Department,Division,Shift,Dydivision,Section,post) as a "
    
    Xmain.gsDbDbf.Execute mStr
    
    
    mStr = " Select Crewsize.plant,Crewsize.Shift, " _
        & " Crewsize.Post, " _
        & " sum(Crewsize.Noofworkers) as NosWorker,Sum(isnull(Total,0)) as Total," _
        & " sum(Isnull(TempDataAtten.Present,0)) as Present, " _
        & " sum(Case When Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0)<0 then 0 Else  Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0) End) as Absent, " _
        & " sum(Isnull(TempDataAtten.Leave,0)) as Leave from Crewsize " _
        & " Left outer join Tempdataatten On CrewSize.Plant = TempDataAtten.Location " _
        & " And  Crewsize.Division = TempDataAtten.Division And CrewSize.Section = TempDataAtten.Section and " _
        & " Crewsize.Post = Tempdataatten.Post And Crewsize.Shift = Tempdataatten.Shift Where CrewSize.Section in ('LG - 30') " _
        & " Group By CrewSize.Plant,Crewsize.Shift,Crewsize.Post Order By  Crewsize.Plant,Crewsize.Shift"
    Dim mRec As New ADODB.Recordset
    mRec.Open mStr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
    GridAbsent.Rows = 2
    GridAbsent.Cols = 10
    Dim i As Integer
    i = 0
    GridAbsent.TextMatrix(i, 1) = "Location absent"
    GridAbsent.TextMatrix(i, 2) = "Shift "
    GridAbsent.TextMatrix(i, 3) = "Post "
    GridAbsent.TextMatrix(i, 4) = "Req. Emp. "
    GridAbsent.TextMatrix(i, 5) = "Total emp. "
    GridAbsent.TextMatrix(i, 6) = "Pending / Excess "
    GridAbsent.TextMatrix(i, 7) = "Present "
    GridAbsent.TextMatrix(i, 8) = "Absent "
    GridAbsent.TextMatrix(i, 9) = "Leave "
    
    Dim mNosReq As Double, mNosEmp As Double, mNosPend As Double
    Dim mTotNosReq As Double, mTotNosEmp As Double, mtotNosPend As Double
    Dim mNosPresent As Double, mNosAbsent As Double, mNosLeave As Double
    Dim mTotnosPresent As Double, mTotNosAbsent As Double, mTotNosLeave As Double
    i = 1
    Dim mPlant As String
    Dim j As Integer
    If mRec.EOF <> True Then
        Do While mRec.EOF <> True
            If mPlant <> "" And mPlant <> IIf(IsNull(mRec!Plant) = True, "", mRec!Plant) Then
                GridAbsent.TextMatrix(i, 4) = Val(mNosReq)
                GridAbsent.TextMatrix(i, 5) = Val(mNosEmp)
                GridAbsent.TextMatrix(i, 6) = Val(mNosPend)
                GridAbsent.TextMatrix(i, 7) = Val(mNosPresent)
                GridAbsent.TextMatrix(i, 8) = Val(mNosAbsent)
                GridAbsent.TextMatrix(i, 9) = Val(mNosLeave)
                For j = 1 To 9
                    GridAbsent.Row = i
                    GridAbsent.Col = j
                    GridAbsent.CellBackColor = &HDAF3CF 'light green
                    GridAbsent.CellFontBold = True
                Next
                i = i + 1
                GridAbsent.Rows = GridAbsent.Rows + 1
                GridAbsent.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                GridAbsent.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                GridAbsent.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                GridAbsent.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                GridAbsent.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                GridAbsent.TextMatrix(i, 6) = Val(GridAbsent.TextMatrix(i, 4)) - Val(GridAbsent.TextMatrix(i, 5))
                
                GridAbsent.TextMatrix(i, 7) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                
                GridAbsent.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, "", mRec.Fields(6))
                GridAbsent.TextMatrix(i, 9) = IIf(IsNull(mRec.Fields(7)) = True, 0, mRec.Fields(7))
                
                
                mNosReq = IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mNosPresent = IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mNosPend = Val(GridAbsent.TextMatrix(i, 6))
                
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(GridAbsent.TextMatrix(i, 6))
                
            Else
                GridAbsent.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                GridAbsent.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                GridAbsent.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                GridAbsent.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                GridAbsent.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                GridAbsent.TextMatrix(i, 6) = Val(GridAbsent.TextMatrix(i, 4)) - Val(GridAbsent.TextMatrix(i, 5))
                
                GridAbsent.TextMatrix(i, 7) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                
                GridAbsent.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, "", mRec.Fields(6))
                GridAbsent.TextMatrix(i, 9) = IIf(IsNull(mRec.Fields(7)) = True, 0, mRec.Fields(7))
                
                mNosReq = mNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = mNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = mNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = mNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                
                mNosPresent = mNosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                
                mNosPend = mNosPend + Val(GridAbsent.TextMatrix(i, 6))
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(GridAbsent.TextMatrix(i, 6))
            End If
            mPlant = IIf(IsNull(mRec!Plant) = True, "", mRec!Plant)
            i = i + 1
            GridAbsent.Rows = GridAbsent.Rows + 1
            mRec.MoveNext
        Loop
    End If
    mRec.Close
    'GridAbsent.WordWrap = True
    'GridAbsent.RowHeight(0) = 500
    GridAbsent.WordWrap = True
    GridAbsent.RowHeight(0) = 500
    GridAbsent.ColWidth(0) = 0
    GridAbsent.ColWidth(1) = 800
    GridAbsent.ColWidth(2) = 800
    GridAbsent.ColWidth(3) = 1200
    GridAbsent.ColWidth(4) = 1000
    GridAbsent.ColWidth(5) = 1000
    GridAbsent.ColWidth(6) = 1000
    GridAbsent.ColWidth(7) = 800
    GridAbsent.ColWidth(8) = 900
    GridAbsent.ColWidth(9) = 900
    GridAbsent.TextMatrix(i, 4) = Val(mNosReq)
    GridAbsent.TextMatrix(i, 5) = Val(mNosEmp)
    GridAbsent.TextMatrix(i, 6) = Val(mNosPend)
    GridAbsent.TextMatrix(i, 7) = Val(mNosPresent)
    GridAbsent.TextMatrix(i, 8) = Val(mNosAbsent)
    GridAbsent.TextMatrix(i, 9) = Val(mNosLeave)
                For j = 1 To 9
                    GridAbsent.Row = i
                    GridAbsent.Col = j
                    GridAbsent.CellBackColor = &HDAF3CF 'light green
                    GridAbsent.CellFontBold = True
                Next
    
    i = GridAbsent.Rows
    GridAbsent.Rows = GridAbsent.Rows + 1
    
    GridAbsent.TextMatrix(i, 1) = "Grand Total "
    GridAbsent.TextMatrix(i, 4) = Val(mTotNosReq)
    GridAbsent.TextMatrix(i, 5) = Val(mTotNosEmp)
    GridAbsent.TextMatrix(i, 6) = Val(mtotNosPend)
    GridAbsent.TextMatrix(i, 7) = Val(mTotnosPresent)
    GridAbsent.TextMatrix(i, 8) = Val(mTotNosAbsent)
    GridAbsent.TextMatrix(i, 9) = Val(mTotNosLeave)
            For j = 1 To 9
                    GridAbsent.Row = i
                    GridAbsent.Col = j
                    GridAbsent.CellBackColor = &H808000    'light green
                    GridAbsent.CellFontBold = True
                    GridAbsent.CellForeColor = vbWhite
            Next
            j = 1
    For i = 1 To GridAbsent.Cols - 1
        j = j + 1000
    Next
    GridAbsent.Width = j
    
    
    
    Grid.Left = GridAbsent.Width + Command1.Width + 500
    ''''Summary
    mStr = " Select Crewsize.plant, " _
        & " Crewsize.Post, " _
        & " sum(Crewsize.Noofworkers) as NosWorker,Sum(isnull(Total,0)) as Total," _
        & " sum(Isnull(TempDataAtten.Present,0)) as Present, " _
        & " sum(Case When Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0)<0 then 0 Else  Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0) End) as Absent, " _
        & " sum(Isnull(TempDataAtten.Leave,0)) as Leave from Crewsize " _
        & " Left outer join Tempdataatten On CrewSize.Plant = TempDataAtten.Location " _
        & " And  Crewsize.Division = TempDataAtten.Division And CrewSize.Section = TempDataAtten.Section and " _
        & " Crewsize.Post = Tempdataatten.Post And Crewsize.Shift = Tempdataatten.Shift Where Crewsize.Section in ('LG - 30')" _
        & " Group By CrewSize.Plant,Crewsize.Post Order By  Crewsize.Plant"
    'Dim mRec As New ADODB.Recordset
    mRec.Open mStr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
    
    Grid.Rows = 2
    Grid.Cols = 9
    'Dim i As Integer
    i = 0
    Grid.TextMatrix(i, 1) = "Location "
    Grid.TextMatrix(i, 2) = "Post "
    
    Grid.TextMatrix(i, 3) = "Req. Emp. "
    Grid.TextMatrix(i, 4) = "Total emp. "
    Grid.TextMatrix(i, 5) = "Pending / Excess "
    Grid.TextMatrix(i, 6) = "Present "
    Grid.TextMatrix(i, 7) = "Absent "
    Grid.TextMatrix(i, 8) = "Leave "
    
    mNosReq = 0: mNosEmp = 0: mNosPend = 0
    mTotNosReq = 0: mTotNosEmp = 0: mtotNosPend = 0
    mNosPresent = 0: mNosAbsent = 0: mNosLeave = 0
    mTotnosPresent = 0: mTotNosAbsent = 0: mTotNosLeave = 0
    i = 1
    'Dim mPlant As String
    'Dim j As Integer
    mPlant = ""
    If mRec.EOF <> True Then
        Do While mRec.EOF <> True
            If mPlant <> "" And mPlant <> IIf(IsNull(mRec!Plant) = True, "", mRec!Plant) Then
                Grid.TextMatrix(i, 3) = Val(mNosReq)
                Grid.TextMatrix(i, 4) = Val(mNosEmp)
                Grid.TextMatrix(i, 5) = Val(mNosPend)
                Grid.TextMatrix(i, 6) = Val(mNosPresent)
                Grid.TextMatrix(i, 7) = Val(mNosAbsent)
                Grid.TextMatrix(i, 8) = Val(mNosLeave)
                For j = 1 To 8
                    Grid.Row = i
                    Grid.Col = j
                    Grid.CellBackColor = &HDAF3CF 'light green
                    Grid.CellFontBold = True
                Next
                i = i + 1
                Grid.Rows = Grid.Rows + 1
                Grid.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                Grid.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                Grid.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                Grid.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                'Grid.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                Grid.TextMatrix(i, 5) = Val(Grid.TextMatrix(i, 3)) - Val(Grid.TextMatrix(i, 4))
                Grid.TextMatrix(i, 6) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                Grid.TextMatrix(i, 7) = IIf(IsNull(mRec.Fields(5)) = True, "", mRec.Fields(5))
                Grid.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, 0, mRec.Fields(6))
                
                mNosReq = IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mNosPresent = IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mNosPend = Val(Grid.TextMatrix(i, 5))
                
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(Grid.TextMatrix(i, 5))
                
            Else
                Grid.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                Grid.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                Grid.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                Grid.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                'Grid.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                Grid.TextMatrix(i, 5) = Val(Grid.TextMatrix(i, 3)) - Val(Grid.TextMatrix(i, 4))
                Grid.TextMatrix(i, 6) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                
                Grid.TextMatrix(i, 7) = IIf(IsNull(mRec.Fields(5)) = True, "", mRec.Fields(5))
                Grid.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, 0, mRec.Fields(6))
                
                mNosReq = mNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = mNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = mNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = mNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                
                mNosPresent = mNosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                
                mNosPend = mNosPend + Val(Grid.TextMatrix(i, 5))
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(Grid.TextMatrix(i, 5))
            End If
            mPlant = IIf(IsNull(mRec!Plant) = True, "", mRec!Plant)
            i = i + 1
            Grid.Rows = Grid.Rows + 1
            mRec.MoveNext
        Loop
    End If
    mRec.Close
    Grid.WordWrap = True
    Grid.RowHeight(0) = 500
    Grid.ColWidth(0) = 0
    Grid.ColWidth(1) = 800
    Grid.ColWidth(2) = 1200
    Grid.ColWidth(3) = 800
    Grid.ColWidth(4) = 1000
    Grid.ColWidth(5) = 1000
    Grid.ColWidth(6) = 1000
    Grid.ColWidth(7) = 800
    Grid.ColWidth(8) = 900
    Grid.TextMatrix(i, 3) = Val(mNosReq)
    Grid.TextMatrix(i, 4) = Val(mNosEmp)
    Grid.TextMatrix(i, 5) = Val(mNosPend)
    Grid.TextMatrix(i, 6) = Val(mNosPresent)
    Grid.TextMatrix(i, 7) = Val(mNosAbsent)
    Grid.TextMatrix(i, 8) = Val(mNosLeave)
                For j = 1 To 8
                    Grid.Row = i
                    Grid.Col = j
                    Grid.CellBackColor = &HDAF3CF 'light green
                    Grid.CellFontBold = True
                Next
    
    i = Grid.Rows
    Grid.Rows = Grid.Rows + 1
    
    Grid.TextMatrix(i, 1) = "Grand Total "
    Grid.TextMatrix(i, 3) = Val(mTotNosReq)
    Grid.TextMatrix(i, 4) = Val(mTotNosEmp)
    Grid.TextMatrix(i, 5) = Val(mtotNosPend)
    Grid.TextMatrix(i, 6) = Val(mTotnosPresent)
    Grid.TextMatrix(i, 7) = Val(mTotNosAbsent)
    Grid.TextMatrix(i, 8) = Val(mTotNosLeave)
            For j = 1 To 8
                    Grid.Row = i
                    Grid.Col = j
                    Grid.CellBackColor = &H808000    'light green
                    Grid.CellFontBold = True
                    Grid.CellForeColor = vbWhite
            Next
            j = 1
    For i = 1 To Grid.Cols - 1
        j = j + 1000
    Next
    Grid.Width = j
    Grid.Height = GridAbsent.Height

End Sub

Private Sub Form_Load()
   FrmDashBoard.Top = 0
   FrmDashBoard.Left = 0
   FrmDashBoard.Height = Screen.Height
   FrmDashBoard.Width = Screen.Width
   GridAbsent.Top = Label1.Top + 500
   GridAbsent.Width = FrmDashBoard.Width - 900
   GridAbsent.Height = FrmDashBoard.Height - 1500
   GridAbsent.Left = Command1.Width + 200
   
    
    Dim mStr As String
    
    Label1.Caption = "Shiftwise Worker In Out Report"
    Label4.Caption = "Plantwise Worker Req. Summary"
    Label1.Visible = True
    Label4.Visible = True
    Label4.Left = Grid.Left
    cmdExcel2.Left = Grid.Left + Label4.Width + 500
    Label1.Left = GridAbsent.Left
    Command2.Left = Label1.Width + Command1.Width
    FrmDashBoard.StatusBar1.SimpleText = "Shiftwise / Plantwise Worker In Out Summary"
    Dim mRs As New ADODB.Recordset
    mRs.Open "Select 'ALL' Union ALl Select Distinct Name From Shift", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
      Do While mRs.EOF <> True
         CmbShift.AddItem mRs.Fields(0)
         mRs.MoveNext
      Loop
    End If
    mRs.Close
   
   GridAbsent.FixedCols = 1
   
    If FindValue("Select Name from Sysobjects where Name='TempDataAtten'") <> "" Then
        Xmain.gsDbDbf.Execute "Drop Table TempDataAtten "
    End If
    
    If FindValue("Select Name from Sysobjects where Name='TempDataAtten1'") <> "" Then
        Xmain.gsDbDbf.Execute "Drop Table TempDataAtten1 "
    End If
  
   mStr = " Select * into TempDataAtten1 from (Select Count(isnull(employee.empid,0)) as Total, F007 as Location,Dept.Name as Department,F002 as Division,Shift.Name as Shift," _
        & " f003 as dydivision,f004 as Section,Post.name as post,isnull((select Count(*) From Inoutdetails I Where " _
        & " I.empid = employee.Empid And Convert(varchar(10),ADate,103) = convert(varchar(10),getDate()-1,103)  And " _
        & " I.Intime <>'1900-01-01 00:00:00.000'),0) as Present, " _
        & " Count(Isnull(Employee.Empid,0))-isnull((select Count(*) From Inoutdetails I Where " _
        & " I.empid = employee.Empid And Convert(varchar(10),ADate,103) = convert(varchar(10),getDate()-1,103)  And " _
        & " I.Intime <>'1900-01-01 00:00:00.000'),0) as Absent, " _
        & " isnull((select distinct Count(empid)  from leaveappl where  Convert(nvarchar(11), getdate()-1, 113)" _
        & " between LeaveAppl.FromDt  And LeaveAppl.todt and empid =employee.empid),0) as Leave    from  employee " _
        & " inner join Addon@E on Employee.empid = addon@e.code " _
        & " inner join post on post.code = employee.postno inner join dept on dept.code = employee.Deptno " _
        & "  Inner Join Shift  On  Shift.Code = Employee.Shift " _
        & "  Where  Employee.Status ='W' " _
        & " Group By Employee.Empid,F007,Dept.Name,F002,f003,f004,Post.name,Shift.name " _
        & "   ) as a "
    
    
    Xmain.gsDbDbf.Execute mStr
    
    mStr = "Select * into TempDataAtten from (Select Location,Department,Division,Shift,Dydivision,Section,post," _
        & " Sum(Total) as Total,Sum(Present) as Present,Sum(Absent) as Absent,Sum(Leave) as Leave from tempdataatten1 " _
        & " Group by Location,Department,Division,Shift,Dydivision,Section,post) as a "
    
    Xmain.gsDbDbf.Execute mStr
    
    
    mStr = " Select Crewsize.plant,Crewsize.Shift, " _
        & " Crewsize.Post, " _
        & " sum(Crewsize.Noofworkers) as NosWorker,Sum(isnull(Total,0)) as Total," _
        & " sum(Isnull(TempDataAtten.Present,0)) as Present, " _
        & " sum(Case When Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0)<0 then 0 Else  Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0) End) as Absent, " _
        & " sum(Isnull(TempDataAtten.Leave,0)) as Leave from Crewsize " _
        & " Left outer join Tempdataatten On CrewSize.Plant = TempDataAtten.Location " _
        & " And  Crewsize.Division = TempDataAtten.Division And CrewSize.Section = TempDataAtten.Section and " _
        & " Crewsize.Post = Tempdataatten.Post And Crewsize.Shift = Tempdataatten.Shift " _
        & " Group By CrewSize.Plant,Crewsize.Shift,Crewsize.Post Order By  Crewsize.Plant,Crewsize.Shift"
    
    Dim mRec As New ADODB.Recordset
    mRec.Open mStr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
    GridAbsent.Rows = 2
    GridAbsent.Cols = 10
    Dim i As Integer
    i = 0
    GridAbsent.TextMatrix(i, 1) = "Location absent"
    GridAbsent.TextMatrix(i, 2) = "Shift "
    GridAbsent.TextMatrix(i, 3) = "Post "
    GridAbsent.TextMatrix(i, 4) = "Req. Emp. "
    GridAbsent.TextMatrix(i, 5) = "Total emp. "
    GridAbsent.TextMatrix(i, 6) = "Pending / Excess "
    GridAbsent.TextMatrix(i, 7) = "Present "
    GridAbsent.TextMatrix(i, 8) = "Absent "
    GridAbsent.TextMatrix(i, 9) = "Leave "
    
    Dim mNosReq As Double, mNosEmp As Double, mNosPend As Double
    Dim mTotNosReq As Double, mTotNosEmp As Double, mtotNosPend As Double
    Dim mNosPresent As Double, mNosAbsent As Double, mNosLeave As Double
    Dim mTotnosPresent As Double, mTotNosAbsent As Double, mTotNosLeave As Double
    i = 1
    Dim mPlant As String
    Dim j As Integer
    If mRec.EOF <> True Then
        Do While mRec.EOF <> True
            If mPlant <> "" And mPlant <> IIf(IsNull(mRec!Plant) = True, "", mRec!Plant) Then
                GridAbsent.TextMatrix(i, 4) = Val(mNosReq)
                GridAbsent.TextMatrix(i, 5) = Val(mNosEmp)
                GridAbsent.TextMatrix(i, 6) = Val(mNosPend)
                GridAbsent.TextMatrix(i, 7) = Val(mNosPresent)
                GridAbsent.TextMatrix(i, 8) = Val(mNosAbsent)
                GridAbsent.TextMatrix(i, 9) = Val(mNosLeave)
                For j = 1 To 9
                    GridAbsent.Row = i
                    GridAbsent.Col = j
                    GridAbsent.CellBackColor = &HDAF3CF 'light green
                    GridAbsent.CellFontBold = True
                Next
                i = i + 1
                GridAbsent.Rows = GridAbsent.Rows + 1
                GridAbsent.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                GridAbsent.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                GridAbsent.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                GridAbsent.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                GridAbsent.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                GridAbsent.TextMatrix(i, 6) = Val(GridAbsent.TextMatrix(i, 4)) - Val(GridAbsent.TextMatrix(i, 5))
                
                GridAbsent.TextMatrix(i, 7) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                
                GridAbsent.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, "", mRec.Fields(6))
                GridAbsent.TextMatrix(i, 9) = IIf(IsNull(mRec.Fields(7)) = True, 0, mRec.Fields(7))
                
                
                mNosReq = IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mNosPresent = IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mNosPend = Val(GridAbsent.TextMatrix(i, 6))
                
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(GridAbsent.TextMatrix(i, 6))
                
            Else
                GridAbsent.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                GridAbsent.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                GridAbsent.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                GridAbsent.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                GridAbsent.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                GridAbsent.TextMatrix(i, 6) = Val(GridAbsent.TextMatrix(i, 4)) - Val(GridAbsent.TextMatrix(i, 5))
                
                GridAbsent.TextMatrix(i, 7) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                
                GridAbsent.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, "", mRec.Fields(6))
                GridAbsent.TextMatrix(i, 9) = IIf(IsNull(mRec.Fields(7)) = True, 0, mRec.Fields(7))
                
                mNosReq = mNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = mNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = mNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = mNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                
                mNosPresent = mNosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                
                mNosPend = mNosPend + Val(GridAbsent.TextMatrix(i, 6))
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(GridAbsent.TextMatrix(i, 6))
            End If
            mPlant = IIf(IsNull(mRec!Plant) = True, "", mRec!Plant)
            i = i + 1
            GridAbsent.Rows = GridAbsent.Rows + 1
            mRec.MoveNext
        Loop
    End If
    mRec.Close
    'GridAbsent.WordWrap = True
    'GridAbsent.RowHeight(0) = 500
    GridAbsent.WordWrap = True
    GridAbsent.RowHeight(0) = 500
    GridAbsent.ColWidth(0) = 0
    GridAbsent.ColWidth(1) = 800
    GridAbsent.ColWidth(2) = 800
    GridAbsent.ColWidth(3) = 1200
    GridAbsent.ColWidth(4) = 1000
    GridAbsent.ColWidth(5) = 1000
    GridAbsent.ColWidth(6) = 1000
    GridAbsent.ColWidth(7) = 800
    GridAbsent.ColWidth(8) = 900
    GridAbsent.ColWidth(9) = 900
    GridAbsent.TextMatrix(i, 4) = Val(mNosReq)
    GridAbsent.TextMatrix(i, 5) = Val(mNosEmp)
    GridAbsent.TextMatrix(i, 6) = Val(mNosPend)
    GridAbsent.TextMatrix(i, 7) = Val(mNosPresent)
    GridAbsent.TextMatrix(i, 8) = Val(mNosAbsent)
    GridAbsent.TextMatrix(i, 9) = Val(mNosLeave)
                For j = 1 To 9
                    GridAbsent.Row = i
                    GridAbsent.Col = j
                    GridAbsent.CellBackColor = &HDAF3CF 'light green
                    GridAbsent.CellFontBold = True
                Next
    
    i = GridAbsent.Rows
    GridAbsent.Rows = GridAbsent.Rows + 1
    
    GridAbsent.TextMatrix(i, 1) = "Grand Total "
    GridAbsent.TextMatrix(i, 4) = Val(mTotNosReq)
    GridAbsent.TextMatrix(i, 5) = Val(mTotNosEmp)
    GridAbsent.TextMatrix(i, 6) = Val(mtotNosPend)
    GridAbsent.TextMatrix(i, 7) = Val(mTotnosPresent)
    GridAbsent.TextMatrix(i, 8) = Val(mTotNosAbsent)
    GridAbsent.TextMatrix(i, 9) = Val(mTotNosLeave)
            For j = 1 To 9
                    GridAbsent.Row = i
                    GridAbsent.Col = j
                    GridAbsent.CellBackColor = &H808000    'light green
                    GridAbsent.CellFontBold = True
                    GridAbsent.CellForeColor = vbWhite
            Next
            j = 1
    For i = 1 To GridAbsent.Cols - 1
        j = j + 1000
    Next
    GridAbsent.Width = j
    
    
    
    Grid.Left = GridAbsent.Width + Command1.Width + 500
    ''''Summary
    mStr = " Select Crewsize.plant, " _
        & " Crewsize.Post, " _
        & " sum(Crewsize.Noofworkers) as NosWorker,Sum(isnull(Total,0)) as Total," _
        & " sum(Isnull(TempDataAtten.Present,0)) as Present, " _
        & " sum(Case When Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0)<0 then 0 Else  Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0) End) as Absent, " _
        & " sum(Isnull(TempDataAtten.Leave,0)) as Leave from Crewsize " _
        & " Left outer join Tempdataatten On CrewSize.Plant = TempDataAtten.Location " _
        & " And  Crewsize.Division = TempDataAtten.Division And CrewSize.Section = TempDataAtten.Section and " _
        & " Crewsize.Post = Tempdataatten.Post And Crewsize.Shift = Tempdataatten.Shift " _
        & " Group By CrewSize.Plant,Crewsize.Post Order By  Crewsize.Plant"
    'Dim mRec As New ADODB.Recordset
    mRec.Open mStr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
    
    Grid.Rows = 2
    Grid.Cols = 9
    'Dim i As Integer
    i = 0
    Grid.TextMatrix(i, 1) = "Location "
    Grid.TextMatrix(i, 2) = "Post "
    
    Grid.TextMatrix(i, 3) = "Req. Emp. "
    Grid.TextMatrix(i, 4) = "Total emp. "
    Grid.TextMatrix(i, 5) = "Pending / Excess "
    Grid.TextMatrix(i, 6) = "Present "
    Grid.TextMatrix(i, 7) = "Absent "
    Grid.TextMatrix(i, 8) = "Leave "
    
    mNosReq = 0: mNosEmp = 0: mNosPend = 0
    mTotNosReq = 0: mTotNosEmp = 0: mtotNosPend = 0
    mNosPresent = 0: mNosAbsent = 0: mNosLeave = 0
    mTotnosPresent = 0: mTotNosAbsent = 0: mTotNosLeave = 0
    i = 1
    'Dim mPlant As String
    'Dim j As Integer
    mPlant = ""
    If mRec.EOF <> True Then
        Do While mRec.EOF <> True
            If mPlant <> "" And mPlant <> IIf(IsNull(mRec!Plant) = True, "", mRec!Plant) Then
                Grid.TextMatrix(i, 3) = Val(mNosReq)
                Grid.TextMatrix(i, 4) = Val(mNosEmp)
                Grid.TextMatrix(i, 5) = Val(mNosPend)
                Grid.TextMatrix(i, 6) = Val(mNosPresent)
                Grid.TextMatrix(i, 7) = Val(mNosAbsent)
                Grid.TextMatrix(i, 8) = Val(mNosLeave)
                For j = 1 To 8
                    Grid.Row = i
                    Grid.Col = j
                    Grid.CellBackColor = &HDAF3CF 'light green
                    Grid.CellFontBold = True
                Next
                i = i + 1
                Grid.Rows = Grid.Rows + 1
                Grid.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                Grid.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                Grid.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                Grid.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                'Grid.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                Grid.TextMatrix(i, 5) = Val(Grid.TextMatrix(i, 3)) - Val(Grid.TextMatrix(i, 4))
                Grid.TextMatrix(i, 6) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                Grid.TextMatrix(i, 7) = IIf(IsNull(mRec.Fields(5)) = True, "", mRec.Fields(5))
                Grid.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, 0, mRec.Fields(6))
                
                mNosReq = IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mNosPresent = IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mNosPend = Val(Grid.TextMatrix(i, 5))
                
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(Grid.TextMatrix(i, 5))
                
            Else
                Grid.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                Grid.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                Grid.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                Grid.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                'Grid.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                Grid.TextMatrix(i, 5) = Val(Grid.TextMatrix(i, 3)) - Val(Grid.TextMatrix(i, 4))
                Grid.TextMatrix(i, 6) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                
                Grid.TextMatrix(i, 7) = IIf(IsNull(mRec.Fields(5)) = True, "", mRec.Fields(5))
                Grid.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, 0, mRec.Fields(6))
                
                mNosReq = mNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = mNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = mNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = mNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                
                mNosPresent = mNosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                
                mNosPend = mNosPend + Val(Grid.TextMatrix(i, 5))
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(Grid.TextMatrix(i, 5))
            End If
            mPlant = IIf(IsNull(mRec!Plant) = True, "", mRec!Plant)
            i = i + 1
            Grid.Rows = Grid.Rows + 1
            mRec.MoveNext
        Loop
    End If
    mRec.Close
    Grid.WordWrap = True
    Grid.RowHeight(0) = 500
    Grid.ColWidth(0) = 0
    Grid.ColWidth(1) = 800
    Grid.ColWidth(2) = 1200
    Grid.ColWidth(3) = 800
    Grid.ColWidth(4) = 1000
    Grid.ColWidth(5) = 1000
    Grid.ColWidth(6) = 1000
    Grid.ColWidth(7) = 800
    Grid.ColWidth(8) = 900
    Grid.TextMatrix(i, 3) = Val(mNosReq)
    Grid.TextMatrix(i, 4) = Val(mNosEmp)
    Grid.TextMatrix(i, 5) = Val(mNosPend)
    Grid.TextMatrix(i, 6) = Val(mNosPresent)
    Grid.TextMatrix(i, 7) = Val(mNosAbsent)
    Grid.TextMatrix(i, 8) = Val(mNosLeave)
                For j = 1 To 8
                    Grid.Row = i
                    Grid.Col = j
                    Grid.CellBackColor = &HDAF3CF 'light green
                    Grid.CellFontBold = True
                Next
    
    i = Grid.Rows
    Grid.Rows = Grid.Rows + 1
    
    Grid.TextMatrix(i, 1) = "Grand Total "
    Grid.TextMatrix(i, 3) = Val(mTotNosReq)
    Grid.TextMatrix(i, 4) = Val(mTotNosEmp)
    Grid.TextMatrix(i, 5) = Val(mtotNosPend)
    Grid.TextMatrix(i, 6) = Val(mTotnosPresent)
    Grid.TextMatrix(i, 7) = Val(mTotNosAbsent)
    Grid.TextMatrix(i, 8) = Val(mTotNosLeave)
            For j = 1 To 8
                    Grid.Row = i
                    Grid.Col = j
                    Grid.CellBackColor = &H808000    'light green
                    Grid.CellFontBold = True
                    Grid.CellForeColor = vbWhite
            Next
            j = 1
    For i = 1 To Grid.Cols - 1
        j = j + 1000
    Next
    Grid.Width = j
    Grid.Height = GridAbsent.Height
    
    
    
    'Postwise szummry
    
    
    'Grid.Left = GridAbsent.Width + Command1.Width + 500
    ''''Summary
    mStr = " Select  " _
        & " Crewsize.Post, " _
        & " sum(Crewsize.Noofworkers) as NosWorker,Sum(isnull(Total,0)) as Total," _
        & " sum(Isnull(TempDataAtten.Present,0)) as Present, " _
        & " sum(Case When Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0)<0 then 0 Else  Isnull(TempDataAtten.Absent,0)-Isnull(TempDataAtten.Leave,0) End) as Absent, " _
        & " sum(Isnull(TempDataAtten.Leave,0)) as Leave from Crewsize " _
        & " Left outer join Tempdataatten On CrewSize.Plant = TempDataAtten.Location " _
        & " And  Crewsize.Division = TempDataAtten.Division And CrewSize.Section = TempDataAtten.Section and " _
        & " Crewsize.Post = Tempdataatten.Post And Crewsize.Shift = Tempdataatten.Shift " _
        & " Group By Crewsize.Post Order By  Crewsize.Post"
    'Dim mRec As New ADODB.Recordset
    mRec.Open mStr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
    
    GridSumm.Rows = 2
    GridSumm.Cols = 8
    'Dim i As Integer
    i = 0
    'GridSumm.TextMatrix(i, 1) = "Location "
    GridSumm.TextMatrix(i, 1) = "Post "
    
    GridSumm.TextMatrix(i, 2) = "Req. Emp. "
    GridSumm.TextMatrix(i, 3) = "Total emp. "
    GridSumm.TextMatrix(i, 4) = "Pending / Excess "
    GridSumm.TextMatrix(i, 5) = "Present "
    GridSumm.TextMatrix(i, 6) = "Absent "
    GridSumm.TextMatrix(i, 7) = "Leave "
    
    mNosReq = 0: mNosEmp = 0: mNosPend = 0
    mTotNosReq = 0: mTotNosEmp = 0: mtotNosPend = 0
    mNosPresent = 0: mNosAbsent = 0: mNosLeave = 0
    mTotnosPresent = 0: mTotNosAbsent = 0: mTotNosLeave = 0
    i = 1
    'Dim mPlant As String
    'Dim j As Integer
    mPlant = ""
    If mRec.EOF <> True Then
        Do While mRec.EOF <> True
                GridSumm.TextMatrix(i, 1) = IIf(IsNull(mRec.Fields(0)) = True, "", mRec.Fields(0))
                GridSumm.TextMatrix(i, 2) = IIf(IsNull(mRec.Fields(1)) = True, "", mRec.Fields(1))
                GridSumm.TextMatrix(i, 3) = IIf(IsNull(mRec.Fields(2)) = True, "", mRec.Fields(2))
                'GridSumm.TextMatrix(i, 4) = IIf(IsNull(mRec.Fields(3)) = True, "", mRec.Fields(3))
                'GridSumm.TextMatrix(i, 5) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                GridSumm.TextMatrix(i, 4) = Val(GridSumm.TextMatrix(i, 2)) - Val(GridSumm.TextMatrix(i, 3))
                GridSumm.TextMatrix(i, 5) = IIf(IsNull(mRec!Present) = True, "", mRec!Present)
                GridSumm.TextMatrix(i, 6) = IIf(IsNull(mRec.Fields(4)) = True, "", mRec.Fields(4))
                GridSumm.TextMatrix(i, 7) = IIf(IsNull(mRec.Fields(5)) = True, "", mRec.Fields(5))
                'GridSumm.TextMatrix(i, 8) = IIf(IsNull(mRec.Fields(6)) = True, 0, mRec.Fields(6))
                
                mNosReq = mNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mNosEmp = mNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mNosAbsent = mNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mNosLeave = mNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                
                mNosPresent = mNosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                
                mNosPend = mNosPend + Val(GridSumm.TextMatrix(i, 4))
                mTotNosReq = mTotNosReq + IIf(IsNull(mRec!Nosworker) = True, 0, mRec!Nosworker)
                mTotNosEmp = mTotNosEmp + IIf(IsNull(mRec!Total) = True, 0, mRec!Total)
                mTotNosAbsent = mTotNosAbsent + IIf(IsNull(mRec!Absent) = True, 0, mRec!Absent)
                mTotNosLeave = mTotNosLeave + IIf(IsNull(mRec!Leave) = True, 0, mRec!Leave)
                mTotnosPresent = mTotnosPresent + IIf(IsNull(mRec!Present) = True, 0, mRec!Present)
                mtotNosPend = mtotNosPend + Val(GridSumm.TextMatrix(i, 4))
            'mPlant = IIf(IsNull(mRec!Post) = True, "", mRec!Post)
            i = i + 1
            GridSumm.Rows = GridSumm.Rows + 1
            mRec.MoveNext
        Loop
    End If
    mRec.Close
    GridSumm.WordWrap = True
    GridSumm.RowHeight(0) = 500
    GridSumm.ColWidth(0) = 0
    GridSumm.ColWidth(1) = 800
    GridSumm.ColWidth(2) = 1200
    GridSumm.ColWidth(3) = 800
    GridSumm.ColWidth(4) = 1000
    GridSumm.ColWidth(5) = 1000
    GridSumm.ColWidth(6) = 1000
    GridSumm.ColWidth(7) = 800
    'GridSumm.ColWidth(8) = 900
    GridSumm.TextMatrix(i, 2) = Val(mNosReq)
    GridSumm.TextMatrix(i, 3) = Val(mNosEmp)
    GridSumm.TextMatrix(i, 4) = Val(mNosPend)
    GridSumm.TextMatrix(i, 5) = Val(mNosPresent)
    GridSumm.TextMatrix(i, 6) = Val(mNosAbsent)
    GridSumm.TextMatrix(i, 7) = Val(mNosLeave)
                For j = 1 To 7
                    GridSumm.Row = i
                    GridSumm.Col = j
                    GridSumm.CellBackColor = &HDAF3CF 'light green
                    GridSumm.CellFontBold = True
                Next
    
    i = GridSumm.Rows
    GridSumm.Rows = GridSumm.Rows + 1
    
    GridSumm.TextMatrix(i, 1) = "Grand Total "
    GridSumm.TextMatrix(i, 2) = Val(mTotNosReq)
    GridSumm.TextMatrix(i, 3) = Val(mTotNosEmp)
    GridSumm.TextMatrix(i, 4) = Val(mtotNosPend)
    GridSumm.TextMatrix(i, 5) = Val(mTotnosPresent)
    GridSumm.TextMatrix(i, 6) = Val(mTotNosAbsent)
    GridSumm.TextMatrix(i, 7) = Val(mTotNosLeave)
            For j = 1 To 7
                    GridSumm.Row = i
                    GridSumm.Col = j
                    GridSumm.CellBackColor = &H808000    'light green
                    GridSumm.CellFontBold = True
                    GridSumm.CellForeColor = vbWhite
            Next
            j = 1
    For i = 1 To GridSumm.Cols - 1
        j = j + 1000
    Next
    GridSumm.Width = j
    GridSumm.Height = GridAbsent.Height
    GridSumm.Left = GridAbsent.Left + Command1.Width + Grid.Width + 500
    GridSumm.Visible = True
End Sub

Private Sub Grid_Click()
    GridSumm.Left = Grid.Left
    Grid.Visible = False
    GridSumm.Visible = True
End Sub

Private Sub GridSumm_Click()
    GridSumm.Left = GridAbsent.Left + Command1.Width + Grid.Width + 500
    Grid.Visible = True
End Sub
