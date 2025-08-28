VERSION 5.00
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmOrderCloseFlanges 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "Fittings Order Close"
   ClientHeight    =   2070
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4155
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   2070
   ScaleWidth      =   4155
   StartUpPosition =   3  'Windows Default
   Begin XButtons.XButton CmdAccept 
      Height          =   525
      Left            =   1200
      TabIndex        =   0
      Tag             =   "PROD"
      Top             =   1320
      Width           =   1830
      _ExtentX        =   3228
      _ExtentY        =   926
      ForeColor       =   0
      Caption         =   "&Manual Close"
      Picture         =   "FrmOrderCloseFlanges.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2492356
   End
End
Attribute VB_Name = "FrmOrderCloseFlanges"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdaccept_Click()
    Dim mRs As New ADODB.Recordset
    Dim mRec As New ADODB.Recordset
    If FindValue("Select isnull(Name,'') from Sysobjects Where Name = 'TmpOrderUpdate'") <> "" Then
        CnnDatabase.Execute "Drop Table TmpOrderUpdate"
    End If
    CnnDatabase.Execute "Select Branch+Yearcode+Type+Prefix+Sno+Srl as Link ,Sum(Qty2)-isnull((Select isnull(Sum(Abs(Qty2)),0)  From Stock S Where Branch='SLCHND' " _
             & "   And Yearcode>='00101042023' And Subtype='OC' And OrdNumber = Ordersstk.Yearcode+Ordersstk.Type+Ordersstk.Prefix+Ordersstk.Sno+Ordersstk.Srl),0) as PendingPcs, " _
             & "   Sum(Pending) as Pending into TmpOrderUpdate from Ordersstk Where Ordersstk.Branch='SLCHND' And Yearcode>='00101042023' And Ordersstk.SubType = 'OS' And" _
             & "    Ordersstk.Code in (Select Code from ItemMaster Where Flag='L'  And GRP = '100498') Group BY Branch+Yearcode+Type+Prefix+Sno+Srl,Yearcode+Type+Prefix+Sno+Srl "
             
    mRs.Open "Select * From TmpOrderUpdate Where PendingPcs<=0", CnnDatabase, adOpenDynamic, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            'If Val(Mrs!Pending) > 0 And Val(Mrs!PendingPcs) <= 0 Then
             CnnDatabase.Execute "Update Ordersstk Set  Cancflag=1 Where Branch='SLCHND' And Branch+Yearcode+type+Prefix+sno+Srl = '" + mRs.Fields(0) + "'"
            'End If
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    MsgBox "Done ", vbOKOnly + vbInformation
End Sub

