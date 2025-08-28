VERSION 5.00
Begin VB.UserControl ucentrybutton 
   BackColor       =   &H00FFFFFF&
   BackStyle       =   0  'Transparent
   ClientHeight    =   750
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10125
   ScaleHeight     =   750
   ScaleWidth      =   10125
   Begin VB.CommandButton cmdadd 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Add"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   0
      Picture         =   "entrybutton.ctx":0000
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton cmdprev 
      BackColor       =   &H00FFFFFF&
      Caption         =   "P&rev."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   4160
      Picture         =   "entrybutton.ctx":08CA
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton cmdprint 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Print"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   8320
      Picture         =   "entrybutton.ctx":0D0C
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton cmdcancel 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Cancel"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   7280
      Picture         =   "entrybutton.ctx":18BA
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton cmdsave 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Save"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   6240
      Picture         =   "entrybutton.ctx":1AC4
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton cmdfind 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Find"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   3120
      Picture         =   "entrybutton.ctx":1F06
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton cmddelete 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Delete"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   2080
      Picture         =   "entrybutton.ctx":2348
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton cmdedit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Edit"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   1040
      Picture         =   "entrybutton.ctx":278A
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton cmdnext 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Next"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   5200
      Picture         =   "entrybutton.ctx":3244
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "E&xit"
      DownPicture     =   "entrybutton.ctx":3686
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   9360
      Picture         =   "entrybutton.ctx":3B6A
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Exit "
      Top             =   0
      Width           =   735
   End
End
Attribute VB_Name = "ucentrybutton"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Public Event cmdaddclick()
Public Event cmdeditclick()
Public Event cmddeleteclick()
Public Event cmdprevclick()
Public Event cmdnextclick()
Public Event cmdprintclick()
Public Event cmdcancelclick()
Public Event cmdsaveclick()
Public Event cmdfindclick()
Public Event cmdexit()
Private Sub cmdadd_Click()
        cmdadd.Enabled = False
        cmdedit.Enabled = False
        cmddelete.Enabled = False
        cmdprev.Enabled = False
        cmdnext.Enabled = False
        cmdsave.Enabled = True
        cmdcancel.Enabled = True
        cmdprint.Enabled = False
        cmdfind.Enabled = False
        'frmmain.StatusBar1.Panels(9) = "Add Mode"
        'frmmain.StatusBar1.Panels(9).Picture = LoadPicture(App.Path + "\Icon\ButtonAdd.ico")
        RaiseEvent cmdaddclick
End Sub
Private Sub cmdcancel_Click()
        cmdadd.Enabled = True
        cmdedit.Enabled = False
        cmddelete.Enabled = False
        cmdprev.Enabled = True
        cmdnext.Enabled = True
        cmdsave.Enabled = False
        cmdcancel.Enabled = False
        cmdprint.Enabled = False
        cmdfind.Enabled = True
        'frmmain.StatusBar1.Panels(9) = "Ready"
        'frmmain.StatusBar1.Panels(9).Picture = LoadPicture(App.Path + "\Icon\ButtonReady.ico")
        RaiseEvent cmdcancelclick
End Sub
Private Sub cmddelete_Click()
        cmdadd.Enabled = True
        cmdedit.Enabled = False
        cmddelete.Enabled = False
        cmdprev.Enabled = True
        cmdnext.Enabled = True
        cmdsave.Enabled = False
        cmdcancel.Enabled = False
        cmdprint.Enabled = False
        cmdfind.Enabled = True
        'frmmain.StatusBar1.Panels(9) = "Delete Mode"
        'frmmain.StatusBar1.Panels(9).Picture = LoadPicture(App.Path + "\Icon\ButtonDelete.ico")
        RaiseEvent cmddeleteclick
End Sub
Private Sub cmdedit_Click()
        cmdadd.Enabled = False
        cmdedit.Enabled = False
        cmddelete.Enabled = False
        cmdprev.Enabled = False
        cmdnext.Enabled = False
        cmdsave.Enabled = True
        cmdcancel.Enabled = True
        cmdprint.Enabled = False
        cmdfind.Enabled = False
        'frmmain.StatusBar1.Panels(9) = "Edit Mode"
        'frmmain.StatusBar1.Panels(9).Picture = LoadPicture(App.Path + "\Icon\ButtonEdit.ico")
        RaiseEvent cmdeditclick
End Sub
Private Sub cmdexit_Click()
        'frmmain.StatusBar1.Panels(9) = "Ready"
        'frmmain.StatusBar1.Panels(9).Picture = LoadPicture(App.Path + "\Icon\ButtonReady.ico")
        RaiseEvent cmdexit
End Sub
Private Sub cmdfind_Click()
        'frmmain.StatusBar1.Panels(9) = "View Mode"
        'frmmain.StatusBar1.Panels(9).Picture = LoadPicture(App.Path + "\Icon\ButtonFind.ICO")
        RaiseEvent cmdfindclick
End Sub
Private Sub cmdnext_Click()
        RaiseEvent cmdnextclick
End Sub
Private Sub cmdprev_Click()
        RaiseEvent cmdprevclick
End Sub
Private Sub cmdprint_Click()
        RaiseEvent cmdprintclick
End Sub
Private Sub cmdsave_Click()
        'frmmain.StatusBar1.Panels(9).Picture = LoadPicture(App.Path + "\Icon\ButtonDelete.ico")
        'frmmain.StatusBar1.Panels(9) = "Saving.."
        RaiseEvent cmdsaveclick
End Sub
Public Function savesetfocus()
        cmdsave.SetFocus
End Function
Public Function savebuttonclose()
        cmdadd.Enabled = True
        cmdedit.Enabled = False
        cmddelete.Enabled = False
        cmdprev.Enabled = True
        cmdnext.Enabled = True
        cmdsave.Enabled = False
        cmdcancel.Enabled = False
        cmdprint.Enabled = False
        cmdfind.Enabled = True
End Function
Public Function buttonload()
       cmdadd.Enabled = True
       cmdedit.Enabled = False
       cmddelete.Enabled = False
       cmdprev.Enabled = True
       cmdnext.Enabled = True
       cmdfind.Enabled = True
       cmdsave.Enabled = False
       cmdcancel.Enabled = False
       cmdprint.Enabled = False
End Function
Public Function editdeleteopen()
       cmdadd.Enabled = True
       cmdedit.Enabled = True
       cmddelete.Enabled = True
       cmdprev.Enabled = True
       cmdnext.Enabled = True
       cmdfind.Enabled = True
       cmdsave.Enabled = False
       cmdcancel.Enabled = False
       cmdprint.Enabled = False
End Function
Private Sub UserControl_Resize()
        UserControl.Height = cmdexit.Height
        UserControl.Width = cmdexit.Left + cmdexit.Width + 25
End Sub
