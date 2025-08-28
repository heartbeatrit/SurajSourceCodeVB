VERSION 5.00
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.UserControl printdoc 
   BackColor       =   &H00FFC0C0&
   ClientHeight    =   4005
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   5175
   Picture         =   "PrintDoc.ctx":0000
   ScaleHeight     =   4005
   ScaleWidth      =   5175
   Begin XButtons.XButton CmdPrint 
      Height          =   495
      Left            =   3000
      TabIndex        =   11
      Top             =   3360
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   873
      ForeColor       =   0
      Caption         =   "   Print"
      TextJustify     =   0
      Picture         =   "PrintDoc.ctx":7993
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2425570
   End
   Begin VB.Frame Frame2 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      Caption         =   "Print Quality"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000009&
      Height          =   1095
      Left            =   120
      TabIndex        =   8
      Top             =   1920
      Width           =   2055
      Begin VB.OptionButton optgraphic 
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         Caption         =   "Graphic"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000009&
         Height          =   255
         Left            =   240
         TabIndex        =   10
         Top             =   360
         Value           =   -1  'True
         Width           =   1335
      End
      Begin VB.OptionButton optdraft 
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         Caption         =   "Draft"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000009&
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   720
         Width           =   1335
      End
   End
   Begin VB.ComboBox cmbdesign 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   960
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   720
      Width           =   3975
   End
   Begin VB.ComboBox cmbprinter 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   960
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1200
      Width           =   3975
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      Caption         =   "Page Oriention"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000009&
      Height          =   1095
      Left            =   2760
      TabIndex        =   0
      Top             =   1920
      Width           =   2175
      Begin VB.OptionButton optportrait 
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         Caption         =   "Portrait"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000009&
         Height          =   240
         Left            =   240
         TabIndex        =   2
         Top             =   360
         Value           =   -1  'True
         Width           =   1575
      End
      Begin VB.OptionButton optlandscape 
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         Caption         =   "Landscape"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000009&
         Height          =   255
         Left            =   240
         TabIndex        =   1
         Top             =   720
         Width           =   1575
      End
   End
   Begin XButtons.XButton cmdcancel 
      Height          =   495
      Left            =   4080
      TabIndex        =   12
      Top             =   3360
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   873
      ForeColor       =   0
      Caption         =   "  Cancel"
      TextJustify     =   0
      Picture         =   "PrintDoc.ctx":7CE5
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2425570
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Design"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   720
      Width           =   855
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00FFFFC0&
      Height          =   4005
      Left            =   0
      Top             =   0
      Width           =   5175
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Printer"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   120
      TabIndex        =   5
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
      ForeColor       =   &H80000009&
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   1815
   End
   Begin VB.Line Line3 
      X1              =   0
      X2              =   5160
      Y1              =   3240
      Y2              =   3240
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
    Dim mlist  As ListItem
    Public cnndatabase As New ADODB.Connection
    Public gnTfatSet As String
Private Sub cmbdesign_Click()
    mdesignname = cmbdesign.Text
End Sub
Private Sub cmdcancel_Click()
    RaiseEvent cancelprint
End Sub
Private Sub cmdPrint_Click()
        If cmbdesign.Text = "" Then Exit Sub
        
        If cmbprinter.Text = "" Then
           cmbprinter.SetFocus
        End If
        
        For Each mPrinter In Printers
            If mPrinter.DeviceName = cmbprinter.Text Then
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
        RaiseEvent printdoc
End Sub

Private Sub UserControl_Initialize()
        For Each mPrinter In Printers
            cmbprinter.AddItem mPrinter.DeviceName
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
    If xsubtype = "Bonus" Then
       Call comboboxaddfromdata(cmbdesign, "select code from " + gnTfatSet + ".DBO.tfatformats where subtype='()' and Code like '%Bonus%' order by code", "code")
    Else
       Call comboboxaddfromdata(cmbdesign, "select code from " + gnTfatSet + ".DBO.tfatformats where subtype='()' and Code like '%Employee Full & Final%' order by code", "code")
    End If
End Function



