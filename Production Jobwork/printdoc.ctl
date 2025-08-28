VERSION 5.00
Begin VB.UserControl printdoc 
   BackColor       =   &H00E0E0E0&
   ClientHeight    =   3750
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   5175
   ScaleHeight     =   3750
   ScaleWidth      =   5175
   Begin VB.TextBox TxtCopy 
      Alignment       =   1  'Right Justify
      Height          =   285
      Left            =   4440
      TabIndex        =   14
      Text            =   "1"
      Top             =   1680
      Width           =   495
   End
   Begin VB.ComboBox cmbdesign 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   960
      Style           =   2  'Dropdown List
      TabIndex        =   12
      Top             =   720
      Width           =   3975
   End
   Begin VB.ComboBox cmbprinter 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   960
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   1200
      Width           =   3975
   End
   Begin VB.CommandButton cmdprint 
      Caption         =   "&Print"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2880
      TabIndex        =   7
      Top             =   3240
      Width           =   975
   End
   Begin VB.CommandButton cmdcancel 
      Caption         =   "&Cancel"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3960
      TabIndex        =   6
      Top             =   3240
      Width           =   975
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Print Quality"
      Height          =   975
      Left            =   240
      TabIndex        =   3
      Top             =   2040
      Visible         =   0   'False
      Width           =   1695
      Begin VB.OptionButton optdraft 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Draft"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   600
         Width           =   1335
      End
      Begin VB.OptionButton optgraphic 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Graphic"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Value           =   -1  'True
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Page Oriention"
      Height          =   975
      Left            =   3240
      TabIndex        =   0
      Top             =   2040
      Width           =   1695
      Begin VB.OptionButton optportrait 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Portrait"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Value           =   -1  'True
         Width           =   1455
      End
      Begin VB.OptionButton optlandscape 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Landscape"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Top             =   600
         Width           =   1455
      End
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "No. of Copies :"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   3120
      TabIndex        =   13
      Top             =   1680
      Width           =   1215
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Design"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   11
      Top             =   720
      Width           =   855
   End
   Begin VB.Shape Shape1 
      Height          =   3735
      Left            =   0
      Top             =   0
      Width           =   5175
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Printer"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   120
      TabIndex        =   10
      Top             =   1200
      Width           =   1215
   End
   Begin VB.Line Line2 
      X1              =   0
      X2              =   5160
      Y1              =   480
      Y2              =   480
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Printing Option"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   240
      TabIndex        =   9
      Top             =   120
      Width           =   1815
   End
   Begin VB.Line Line3 
      X1              =   0
      X2              =   5160
      Y1              =   3120
      Y2              =   3120
   End
End
Attribute VB_Name = "printdoc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
    Public mPrinter As Printer
    Public mprintform As Form
    Public xsubtype As String
    Public Event printdoc()
    Public Event cancelprint()
    Public mdesignname As String
    Dim rsdesign As New ADODB.Recordset
    Dim mlist As ListItem
    Public NosofCopy As Integer

Private Sub cmbdesign_Click()
    mdesignname = cmbDesign.text
End Sub

Private Sub cmdcancel_Click()
    RaiseEvent cancelprint
End Sub

Private Sub cmdprint_Click()
        If cmbDesign.text = "" Then Exit Sub
        
        If cmbPrinter.text = "" Then
           cmbPrinter.SetFocus
        End If
        
        For Each mPrinter In Printers
            If mPrinter.DeviceName = cmbPrinter.text Then
               Set Printer = mPrinter
            End If
        Next
        If optportrait.Value = True Then
           Printer.Orientation = 1
        Else
           Printer.Orientation = 2
        End If
        If optdraft.Value = True Then
           Printer.PrintQuality = vbPRPQDraft
        End If
        NosofCopy = txtcopy.text
        RaiseEvent printdoc
End Sub

Private Sub UserControl_Initialize()
        For Each mPrinter In Printers
            cmbPrinter.AddItem mPrinter.DeviceName
        Next
End Sub
Public Function dsubtypename(dsubtype As String)
       'cmbdesign.Clear
       'rsdesign.Open "Select designname from docdesign where subtype='" + dsubtype + "' group by designname", cnndatabase, adOpenKeyset, adLockPessimistic
       'Call comboboxadd(cmbdesign, rsdesign, "designname")
       'rsdesign.Close
End Function
Private Sub UserControl_Resize()
        UserControl.Height = Shape1.Height
        UserControl.Width = Shape1.Width
End Sub
Public Function paperorientionlandscap()
       optlandscape.Value = True
End Function
Public Function paperorientionportraite()
       optportrait.Value = True
End Function
Public Function getdesigndata(xsubtype As String)
       'Call comboboxaddfromdata(cmbDesign, "Select Code from " + gnTfatSet + ".DBO.tfatformats where subtype='" + xsubtype + "' order by code", "code")
       Dim mDoc As New ADODB.Recordset, mStr1 As String, mStr As String
       
       msqlstr = "Select Formats From Doctypes Where Code = '" + gType + "' and Branch = '" + gBranch + "'"
       
       mDoc.Open msqlstr, CnnDatabase, adOpenDynamic, adLockReadOnly
       If mDoc.Fields(0) <> " " Then
        If mDoc.Fields(0) <> "" Then
            Do While mDoc.EOF <> True
                mStr = mDoc.Fields(0)
                If InStr(mStr, ",") <> 0 Then
                   Do While mStr <> ""
                      If InStr(mStr, ",") <> 0 Then
                            mStr1 = Mid(mStr, 1, InStr(mStr, ",") - 1)
                            cmbDesign.AddItem mStr1
                            mStr = Mid(mStr, InStr(mStr, ",") + 1, Len(mStr))
                      Else
                            cmbDesign.AddItem mStr
                            mStr = ""
                      End If
                   Loop
                End If
                mDoc.MoveNext
            Loop
        End If
       mDoc.Close
       Else
            If UCase(gUser) = "SUPER" Then
                Call comboboxaddfromdata(cmbDesign, "Select Code from " + gnTfatSet + ".DBO.tfatformats where subtype='" + xsubtype + "' order by code", "code")
            Else
                Call comboboxaddfromdata(cmbDesign, "Select Code from " + gnTfatSet + ".DBO.tfatformats where subtype='" + xsubtype + "' and Users Like '%" + gUser + "%' order by code", "code")
            End If
        
       End If
End Function
