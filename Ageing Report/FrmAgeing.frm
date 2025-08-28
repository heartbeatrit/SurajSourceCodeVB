VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmAgeing 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "Ageing Report"
   ClientHeight    =   2715
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   5250
   LinkTopic       =   "Form1"
   ScaleHeight     =   2715
   ScaleWidth      =   5250
   StartUpPosition =   3  'Windows Default
   Begin VB.OptionButton Option1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Debtors"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   2880
      TabIndex        =   4
      Top             =   1320
      Width           =   1215
   End
   Begin MSComCtl2.DTPicker Docdate 
      Height          =   375
      Left            =   2880
      TabIndex        =   2
      Top             =   600
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   153812993
      CurrentDate     =   43462
   End
   Begin VB.OptionButton OptCR 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Creditors "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   360
      TabIndex        =   1
      Top             =   1320
      Value           =   -1  'True
      Width           =   1215
   End
   Begin VB.CommandButton CmdGenerate 
      Appearance      =   0  'Flat
      Caption         =   "&Generate "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2760
      TabIndex        =   0
      Top             =   1920
      Width           =   1575
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "As On Date"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   360
      TabIndex        =   3
      Top             =   600
      Width           =   1335
   End
End
Attribute VB_Name = "FrmAgeing"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim cnnData As New ADODB.Connection, gNature001 As String, gnTfatset As String, gBranch As String
Private Sub CmdGenerate_Click()
    If OptCR.Value = True Then
        RepCr
    Else
        RepDr
    End If
    
    
End Sub
Private Function RepCr()
If FindValue("Select isnull(Name,'') from sysobjects Where Name = 'XL'") <> "" Then
        cnnData.Execute "Drop Table XL"
    End If
    If FindValue("Select isnull(Name,'') from sysobjects Where Name = 'XLC'") <> "" Then
        cnnData.Execute "Drop Table XLC"
    End If
    If FindValue("Select isnull(Name,'') from sysobjects Where Name = 'XLD'") <> "" Then
        cnnData.Execute "Drop Table XLD"
    End If
    
    If FindValue("Select isnull(Name,'') from sysobjects Where Name = 'NEWXLD'") <> "" Then
        cnnData.Execute "Drop Table NEWXLD"
    End If
    
    
    Dim mStr As String, mDocdate As String
    mDocdate = Format(Docdate.Value, "DD-MMM-YYYY")
    mStr = "Select Type='OPN',Prefix='Opening ',YearCode,Srl='000000000000001',Sno='00001',Touchvalue,Branch,Code,Cast('01-Apr-2025' as Datetime) as Docdate,Amount=opening,Bal=Opening into xl from Lastyearbal Where branch='" + gBranch + "' and code in (select code from master where flag='L'  And (Basegr='S' or Basegr='U'))"
    cnnData.Execute mStr
    
    mStr = " Insert into xL Select Type,Prefix,YearCode,Srl,Sno,Touchvalue,Branch,ledger.code,docdate,Amount=debit-credit,Bal=Debit-Credit from ledger Where  branch='" + gBranch + "' and docdate<='" + Format(mDocdate, "DD-MMM-YYYY") + "' And ledger.code in (select code from master where flag='L'  And (Basegr='S' or Basegr='U') )"
    cnnData.Execute mStr
    
    cnnData.Execute "Update XL Set Bal=0 "
    cnnData.Execute "Delete from xl where amount=0.00"
    cnnData.Execute "Delete from xl where branch+code in (Select branch+Code from XL group by branch+Code having sum(amount)=0.00)"
    
    cnnData.Execute "Select * into xld from xl where amount>0"
    cnnData.Execute "Select * into xlC from xl where amount<0"
    
    cnnData.Execute "Update XLD set Bal=Amount"
    cnnData.Execute "Update XLC set Amount=-Amount"
    
    cnnData.Execute "Alter table XLC Add ActPending Money"
    cnnData.Execute "Update XLC set Actpending=Amount"
    
    Dim mBal As Double, mPending As Double
    Dim mRs As New ADODB.Recordset, mRs1 As New ADODB.Recordset, mrs2 As New ADODB.Recordset
    'mRs.Open "Select Code,Name from Master Where Flag='L'  And (Basegr='S' or Basegr='U')  Order by Name ", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    
    mRs.Open "Select Code,Name from Master Where Flag='L'  And (Basegr='S' or Basegr='U') Order by Name ", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            FrmAgeing.Caption = "Proccessing For " + mRs!Name
            mStr = "Select * from XLD Where code='" + mRs!Code + "' and branch='" + gBranch + "'  Order by Branch,Code,DocDate"
            mRs1.Open mStr, cnnData, adOpenKeyset, adLockPessimistic, adCmdText
            If mRs1.EOF <> True Then
                Do While mRs1.EOF <> True
                    mPending = mRs1!Amount
                    mrs2.Open "Select * from XLC Where Code='" + mRs!Code + "' and branch='" + gBranch + "' and Actpending > 0 Order by Branch,Code,DocDate", cnnData, adOpenKeyset, adLockPessimistic, adCmdText
                    If mrs2.EOF <> True Then
                        Do While mrs2.EOF <> True
                            'mrs2!srl = mrs2!srl
                            If Val(mPending) > Val(mrs2!ActPending) Then
                                    mBal = Val(mrs2!ActPending)
                                    mRs1!Bal = mRs1!Bal - Val(mBal)
                                    mRs1.Update
                                    mrs2!ActPending = 0
                                    mrs2!Bal = 0
                                    mrs2.Update
                                    mPending = mPending - mBal
                            ElseIf Val(mPending) <= Val(mrs2!ActPending) And mPending <> 0 Then
                                    mBal = Val(mPending)
                                    mRs1!Bal = mRs1!Bal - Val(mBal)
                                    mRs1.Update
                                    mrs2!ActPending = Val(mrs2!ActPending) - Val(mPending)
                                    mrs2!Bal = Val(mrs2!ActPending)
                                    mrs2.Update
                                    mPending = 0
                            ElseIf mPending = 0 Then
                                    Exit Do
                            End If
                            mrs2.MoveNext
                        Loop
                    End If
                    mrs2.Close
                    mRs1.MoveNext
                Loop
            End If
            mRs1.Close
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    If FindValue("Select isnull(Name,'') from sysobjects Where Name = 'XL'") <> "" Then
        cnnData.Execute "Drop Table XL"
    End If
    
    
    mStr = "Select Type,Branch,Code,DocDate,Prefix,Srl,Amount,BalDr=Bal,BalCR=Bal,Age30=Bal,Age60=Bal,Age90=Bal,Age120=Bal,Age150=Bal,Age180=Bal,Age365=Bal,AgeElse=Bal into XL from XLD Where Bal>0"
    cnnData.Execute mStr
    
    cnnData.Execute "Update XL Set BalCr=0,Age30=0,Age60=0,Age90=0,Age120=0,Age150=0,age180=0,Age365=0,AgeElse=0"
    
    mStr = "Insert Into XL Select Type,Branch,Code,DocDate,Prefix,Srl,-Amount as Amount,0.00 as BalDr,ActPending as BalCR,0.00 as Age30,0.00 as Age60,0.00 as Age90,0.00 as Age120,0.00 as Age150,0.00 as Age180,0.00 as Age365,0.00 as AgeElse from XLC Where ActPending>0"
    cnnData.Execute mStr
    
    Dim mPara1 As String, mPara2 As String, mPara3 As String, mPara4 As String, mPara5 As String, mPara6 As String, mPara7 As String
    
    
    mPara1 = Format(DateAdd("D", -45, Format(mDocdate, "DD-MMM-YYYY")), "DD-MMM-YYYY")
    cnnData.Execute " Update XL Set Age30=CONVERT(float,BalDr-BalCr) Where DocDate<='" + Format(mDocdate, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara1, "DD-MMM-YYYY") + "'"
    
    mPara2 = Format(DateAdd("D", -30, Format(mPara1, "DD-MMM-YYYY")), "DD-MMM-YYYY")
    cnnData.Execute " Update XL Set Age60=CONVERT(float,BalDr-BalCr) Where DocDate<='" + Format(mPara1, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara2, "DD-MMM-YYYY") + "'"

    mPara3 = Format(DateAdd("D", -30, Format(mPara2, "DD-MMM-YYYY")), "DD-MMM-YYYY")
    cnnData.Execute " Update XL Set Age90=CONVERT(float,BalDr-BalCr) Where DocDate<='" + Format(mPara2, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara3, "DD-MMM-YYYY") + "'"

    mPara4 = Format(DateAdd("D", -30, Format(mPara3, "DD-MMM-YYYY")), "DD-MMM-YYYY")
    cnnData.Execute " Update XL Set Age120=CONVERT(float,BalDr-BalCr) Where DocDate<='" + Format(mPara3, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara4, "DD-MMM-YYYY") + "'"

    mPara5 = Format(DateAdd("D", -30, Format(mPara4, "DD-MMM-YYYY")), "DD-MMM-YYYY")
    cnnData.Execute " Update XL Set Age150=CONVERT(float,BalDr-BalCr) Where DocDate<='" + Format(mPara4, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara5, "DD-MMM-YYYY") + "'"

    mPara6 = Format(DateAdd("D", -30, Format(mPara5, "DD-MMM-YYYY")), "DD-MMM-YYYY")
    cnnData.Execute " Update XL Set Age180=CONVERT(float,BalDr-BalCr) Where DocDate<='" + Format(mPara5, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara6, "DD-MMM-YYYY") + "'"

    mPara7 = Format(DateAdd("D", -180, Format(mPara6, "DD-MMM-YYYY")), "DD-MMM-YYYY")

    cnnData.Execute " Update XL Set Age365=CONVERT(float,BalDr-BalCr) Where DocDate<='" + Format(mPara6, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara7, "DD-MMM-YYYY") + "'"

    cnnData.Execute " Update XL Set Age365=CONVERT(float,BalDr-BalCr) Where  DocDate<='" + Format(mPara7, "DD-MMM-YYYY") + "'"

    
    If FindValue("Select isnull(Name,'') from sysobjects Where Name = 'XLC'") <> "" Then
        cnnData.Execute "Drop Table XLC"
    End If
    If FindValue("Select isnull(Name,'') from sysobjects Where Name = 'XLD'") <> "" Then
        cnnData.Execute "Drop Table XLD"
    End If
    
    mStr = "Select Branch,Code,Sum(baldr) as BalDr,sum(balcr) as BalCr,Age30=sum(case when DocDate<='" + Format(mDocdate, "DD-MMM-YYYY") + "'" _
        & " And DocDate>'" + Format(mPara1, "DD-MMM-YYYY") + "' Then CONVERT(float,BalDr-BalCr) Else 0.00 End), " _
        & " Age60=sum(case when DocDate<='" + Format(mPara1, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara2, "DD-MMM-YYYY") + "' " _
        & " Then CONVERT(float,BalDr-BalCr) Else 0.00 End),Age90=sum(case when DocDate<='" + Format(mPara2, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara3, "DD-MMM-YYYY") + "' " _
        & " Then CONVERT(float,BalDr-BalCr) Else 0.00 End),Age120=sum(case when DocDate<='" + Format(mPara3, "DD-MMM-YYYY") + "' And DocDate> '" + Format(mPara4, "DD-MMM-YYYY") + "' " _
        & " Then CONVERT(float,BalDr-BalCr) Else 0.00 End),Age150=sum(case when DocDate<='" + Format(mPara4, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara5, "DD-MMM-YYYY") + "' " _
        & " Then CONVERT(float,BalDr-BalCr) Else 0.00 End)," _
        & " Age180=sum(case when DocDate<='" + Format(mPara5, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara6, "DD-MMM-YYYY") + "' " _
        & " Then CONVERT(float,BalDr-BalCr) Else 0.00 End)," _
        & " Age365=sum(case when DocDate<='" + Format(mPara6, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara7, "DD-MMM-YYYY") + "' " _
        & " Then CONVERT(float,BalDr-BalCr) Else 0.00 End)," _
        & " AgeElse=sum(case when DocDate<='" + Format(mPara7, "DD-MMM-YYYY") + "' " _
        & " Then CONVERT(float,BalDr-BalCr) Else 0.00 End), " _
        & " Unadj=sum(BalCr) into NEWXLD from XL  group by Branch,Code"
    
    cnnData.Execute mStr
    
    MsgBox "Ageing Saved in NewXLD Table", vbOKOnly + vbInformation
    
    Unload Me
End Function


Private Function RepDr()
If FindValue("Select isnull(Name,'') from sysobjects Where Name = 'XL'") <> "" Then
        cnnData.Execute "Drop Table XL"
    End If
    If FindValue("Select isnull(Name,'') from sysobjects Where Name = 'XLC'") <> "" Then
        cnnData.Execute "Drop Table XLC"
    End If
    If FindValue("Select isnull(Name,'') from sysobjects Where Name = 'XLD'") <> "" Then
        cnnData.Execute "Drop Table XLD"
    End If
    
    If FindValue("Select isnull(Name,'') from sysobjects Where Name = 'NEWXLD'") <> "" Then
        cnnData.Execute "Drop Table NEWXLD"
    End If
    
    
    Dim mStr As String, mDocdate As String
    mDocdate = Format(Docdate.Value, "DD-MMM-YYYY")
    mStr = "Select Type='OPN',Prefix='Opening ',YearCode,Srl='000000000000001',Sno='00001',Touchvalue,Branch,Code,Cast('01-Apr-2025' as Datetime) as Docdate,Amount=opening,Bal=Opening into xl from Lastyearbal Where branch='" + gBranch + "' and code in (select code from master where flag='L'  And (Basegr='D'))"
    cnnData.Execute mStr
    
    mStr = " Insert into xL Select Type,Prefix,YearCode,Srl,Sno,Touchvalue,Branch,ledger.code,docdate,Amount=debit-credit,Bal=Debit-Credit from ledger Where  branch='" + gBranch + "' and docdate<='" + Format(mDocdate, "DD-MMM-YYYY") + "' And ledger.code in (select code from master where flag='L'  And (Basegr='D') )"
    cnnData.Execute mStr
    
    cnnData.Execute "Update XL Set Bal=0 "
    cnnData.Execute "Delete from xl where amount=0.00"
    cnnData.Execute "Delete from xl where branch+code in (Select branch+Code from XL group by branch+Code having sum(amount)=0.00)"
    
    cnnData.Execute "Select * into xld from xl where amount>0"
    cnnData.Execute "Select * into xlC from xl where amount<0"
    
    cnnData.Execute "Update XLD set Bal=Amount"
    cnnData.Execute "Update XLC set Amount=-Amount"
    
    cnnData.Execute "Alter table XLC Add ActPending Money"
    cnnData.Execute "Update XLC set Actpending=Amount"
    
    Dim mBal As Double, mPending As Double
    Dim mRs As New ADODB.Recordset, mRs1 As New ADODB.Recordset, mrs2 As New ADODB.Recordset
    'mRs.Open "Select Code,Name from Master Where Flag='L'  And (Basegr='S' or Basegr='U')  Order by Name ", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    
    mRs.Open "Select Code,Name from Master Where Flag='L'  And (Basegr='D') Order by Name ", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            FrmAgeing.Caption = "Proccessing For " + mRs!Name
            mStr = "Select * from XLD Where code='" + mRs!Code + "' Order by Branch,Code,DocDate"
            mRs1.Open mStr, cnnData, adOpenKeyset, adLockPessimistic, adCmdText
            If mRs1.EOF <> True Then
                Do While mRs1.EOF <> True
                    mPending = mRs1!Amount
                    mrs2.Open "Select * from XLC Where Code='" + mRs!Code + "' and Actpending > 0 Order by Branch,Code,DocDate", cnnData, adOpenKeyset, adLockPessimistic, adCmdText
                    If mrs2.EOF <> True Then
                        Do While mrs2.EOF <> True
                            'mrs2!srl = mrs2!srl
                            If Val(mPending) > Val(mrs2!ActPending) Then
                                    mBal = Val(mrs2!ActPending)
                                    mRs1!Bal = mRs1!Bal - Val(mBal)
                                    mRs1.Update
                                    mrs2!ActPending = 0
                                    mrs2!Bal = 0
                                    mrs2.Update
                                    mPending = mPending - mBal
                            ElseIf Val(mPending) <= Val(mrs2!ActPending) And mPending <> 0 Then
                                    mBal = Val(mPending)
                                    mRs1!Bal = mRs1!Bal - Val(mBal)
                                    mRs1.Update
                                    mrs2!ActPending = Val(mrs2!ActPending) - Val(mPending)
                                    mrs2!Bal = Val(mrs2!ActPending)
                                    mrs2.Update
                                    mPending = 0
                            ElseIf mPending = 0 Then
                                    Exit Do
                            End If
                            mrs2.MoveNext
                        Loop
                    End If
                    mrs2.Close
                    mRs1.MoveNext
                Loop
            End If
            mRs1.Close
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    If FindValue("Select isnull(Name,'') from sysobjects Where Name = 'XL'") <> "" Then
        cnnData.Execute "Drop Table XL"
    End If
    
    
    mStr = "Select Type,Branch,Code,DocDate,Prefix,Srl,Amount,BalDr=Bal,BalCR=Bal,Age30=Bal,Age60=Bal,Age90=Bal,Age120=Bal,Age150=Bal,Age180=Bal,Age365=Bal,AgeElse=Bal into XL from XLD Where Bal>0"
    cnnData.Execute mStr
    
    cnnData.Execute "Update XL Set BalCr=0,Age30=0,Age60=0,Age90=0,Age120=0,Age150=0,age180=0,Age365=0,AgeElse=0"
    
    mStr = "Insert Into XL Select Type,Branch,Code,DocDate,Prefix,Srl,-Amount as Amount,0.00 as BalDr,ActPending as BalCR,0.00 as Age30,0.00 as Age60,0.00 as Age90,0.00 as Age120,0.00 as Age150,0.00 as Age180,0.00 as Age365,0.00 as AgeElse from XLC Where ActPending>0"
    cnnData.Execute mStr
    
    Dim mPara1 As String, mPara2 As String, mPara3 As String, mPara4 As String, mPara5 As String, mPara6 As String, mPara7 As String
    
    
    mPara1 = Format(DateAdd("D", -30, Format(mDocdate, "DD-MMM-YYYY")), "DD-MMM-YYYY")
    cnnData.Execute " Update XL Set Age30=CONVERT(float,BalDr-BalCr) Where DocDate<='" + Format(mDocdate, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara1, "DD-MMM-YYYY") + "'"
    
    mPara2 = Format(DateAdd("D", -30, Format(mPara1, "DD-MMM-YYYY")), "DD-MMM-YYYY")
    cnnData.Execute " Update XL Set Age60=CONVERT(float,BalDr-BalCr) Where DocDate<='" + Format(mPara1, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara2, "DD-MMM-YYYY") + "'"
    
    mPara3 = Format(DateAdd("D", -30, Format(mPara2, "DD-MMM-YYYY")), "DD-MMM-YYYY")
    cnnData.Execute " Update XL Set Age90=CONVERT(float,BalDr-BalCr) Where DocDate<='" + Format(mPara2, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara3, "DD-MMM-YYYY") + "'"
    
    mPara4 = Format(DateAdd("D", -30, Format(mPara3, "DD-MMM-YYYY")), "DD-MMM-YYYY")
    cnnData.Execute " Update XL Set Age120=CONVERT(float,BalDr-BalCr) Where DocDate<='" + Format(mPara3, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara4, "DD-MMM-YYYY") + "'"
    
    mPara5 = Format(DateAdd("D", -30, Format(mPara4, "DD-MMM-YYYY")), "DD-MMM-YYYY")
    cnnData.Execute " Update XL Set Age150=CONVERT(float,BalDr-BalCr) Where DocDate<='" + Format(mPara4, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara5, "DD-MMM-YYYY") + "'"
    
    mPara6 = Format(DateAdd("D", -30, Format(mPara5, "DD-MMM-YYYY")), "DD-MMM-YYYY")
    cnnData.Execute " Update XL Set Age180=CONVERT(float,BalDr-BalCr) Where DocDate<='" + Format(mPara5, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara6, "DD-MMM-YYYY") + "'"
    
    mPara7 = Format(DateAdd("D", -180, Format(mPara6, "DD-MMM-YYYY")), "DD-MMM-YYYY")
    
    cnnData.Execute " Update XL Set Age365=CONVERT(float,BalDr-BalCr) Where DocDate<='" + Format(mPara6, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara7, "DD-MMM-YYYY") + "'"
    
    cnnData.Execute " Update XL Set Age365=CONVERT(float,BalDr-BalCr) Where  DocDate<='" + Format(mPara7, "DD-MMM-YYYY") + "'"
    
    
    If FindValue("Select isnull(Name,'') from sysobjects Where Name = 'XLC'") <> "" Then
        cnnData.Execute "Drop Table XLC"
    End If
    If FindValue("Select isnull(Name,'') from sysobjects Where Name = 'XLD'") <> "" Then
        cnnData.Execute "Drop Table XLD"
    End If
    
    mStr = "Select Branch,Code,Sum(baldr) as BalDr,sum(balcr) as BalCr,Age30=sum(case when DocDate<='" + Format(mDocdate, "DD-MMM-YYYY") + "'" _
        & " And DocDate>'" + Format(mPara1, "DD-MMM-YYYY") + "' Then CONVERT(float,BalDr-BalCr) Else 0.00 End), " _
        & " Age60=sum(case when DocDate<='" + Format(mPara1, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara2, "DD-MMM-YYYY") + "' " _
        & " Then CONVERT(float,BalDr-BalCr) Else 0.00 End),Age90=sum(case when DocDate<='" + Format(mPara2, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara3, "DD-MMM-YYYY") + "' " _
        & " Then CONVERT(float,BalDr-BalCr) Else 0.00 End),Age120=sum(case when DocDate<='" + Format(mPara3, "DD-MMM-YYYY") + "' And DocDate> '" + Format(mPara4, "DD-MMM-YYYY") + "' " _
        & " Then CONVERT(float,BalDr-BalCr) Else 0.00 End),Age150=sum(case when DocDate<='" + Format(mPara4, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara5, "DD-MMM-YYYY") + "' " _
        & " Then CONVERT(float,BalDr-BalCr) Else 0.00 End)," _
        & " Age180=sum(case when DocDate<='" + Format(mPara5, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara6, "DD-MMM-YYYY") + "' " _
        & " Then CONVERT(float,BalDr-BalCr) Else 0.00 End)," _
        & " Age365=sum(case when DocDate<='" + Format(mPara6, "DD-MMM-YYYY") + "' And DocDate>'" + Format(mPara7, "DD-MMM-YYYY") + "' " _
        & " Then CONVERT(float,BalDr-BalCr) Else 0.00 End)," _
        & " AgeElse=sum(case when DocDate<='" + Format(mPara7, "DD-MMM-YYYY") + "' " _
        & " Then CONVERT(float,BalDr-BalCr) Else 0.00 End), " _
        & " Unadj=sum(BalCr) into NEWXLD from XL  group by Branch,Code"
    
    cnnData.Execute mStr
    
    MsgBox "Ageing Saved in NewXLD Table", vbOKOnly + vbInformation
    
    Unload Me
End Function

Private Sub Form_Load()
    Dim mdatabase As String, mPassword As String
    Dim msqlserver As String, mPwd As String
    
    cnnData.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb"
    Dim rsmain As New ADODB.Recordset
    rsmain.CursorLocation = adUseClient
    rsmain.Open "Select * from sqlserver", cnnData, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        mdatabase = rsmain.Fields("databasename")
        msqlserver = rsmain.Fields("servername")
        gNature001 = rsmain.Fields("nature001")
        gnTfatset = rsmain.Fields("ntfatset")
    End If
    cnnData.Close
    
    'gBranch = "HO"
    gBranch = "SLCHND"
    Docdate = Now
    cnnData.Open "Provider=SQLOLEDB.1;User Id=sa;Password='" + mPassword + "';server=" & msqlserver & ";Initial Catalog=" & mdatabase & ""
    cnnData.CommandTimeout = 1000
End Sub
Public Function FindValue(msqlStr As String)
    On Error GoTo mError
    Dim Rs As New ADODB.Recordset
    FindValue = ""
    Rs.CursorLocation = adUseClient
    Rs.Open msqlStr, cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.RecordCount > 0 Then FindValue = Rs.Fields(0)
    If IsNull(FindValue) = True Then FindValue = ""
    Rs.Close
mError:
    If Err.Number <> 0 Then MsgBox Err.Description
End Function
