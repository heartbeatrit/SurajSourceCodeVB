VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmRegisters 
   Caption         =   "T.Fat ERP "
   ClientHeight    =   9030
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   11955
   OleObjectBlob   =   "frmRegisters.frx":0000
   StartUpPosition =   2  'CenterScreen
End
Attribute VB_Name = "frmRegisters"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cnt As New ADODB.connection
Public rst As New ADODB.Recordset, mrs1 As New ADODB.Recordset
Public rs1 As New ADODB.Recordset, rsl As New ADODB.Recordset ''' Used for Data Fetch '''
Public mrs As New ADODB.Recordset  ''' Used for Filling Combobox '''
Public mIns As New ADODB.Recordset
Public temp As String, rowno As String, temp1 As String
Public page As String, line As String, minv As String, tcode As String
Public incc As Integer, mcount As Integer

Private Sub RS2WS(rs As ADODB.Recordset, TargetCell As Range)
Dim f As Integer, R As Long, c As Integer, w As Long, Currentcell As Range, r1 As Long
Dim sfield As Currency, hfield As Currency, efield As Currency
Dim ctemp As String

Dim rv1  As Range
Dim rv2 As Range
    If rs Is Nothing Then Exit Sub
    If rs.State <> adStateOpen Then Exit Sub
    If TargetCell Is Nothing Then Exit Sub
    
    With Application
        .Calculation = xlCalculationManual
        .ScreenUpdating = False
        .StatusBar = "Writing data from recordset..."
    End With
    
    With TargetCell.Cells(1, 1)
        R = .Row
        c = .Column
    End With
      
    With TargetCell.Parent
        .Range(.Cells(R, c), .Cells(.Rows.Count, c + rs.Fields.Count - 1)).UnMerge
        .Range(.Cells(R, c), .Cells(.Rows.Count, c + rs.Fields.Count - 1)).Clear
        ' clear existing contents
        ' write column headers
        'For f = 0 To rs.Fields.Count - 1
        '   On Error Resume Next
        '   .Cells(r, c + f).Formula = rs.Fields(f).Name
        '    On Error GoTo 0
        'Next f
        ' write records
        On Error Resume Next
        rs.MoveFirst
        On Error GoTo 0
        'R = R - 1
If obRG1.Value = True Then
       
       ''' Header Print '''
        If rsl.EOF Then
        
        Else
            ActiveSheet.Rows.Cells(line, 1).Select
             If ActiveSheet.Rows.Cells(line, 1) = ActiveSheet.Rows.Cells(1, 1) Then
                'line = line + 56
                'ActiveCell.PageBreak = xlPageBreakManual
                ''' Copy Header '''
                para.Activate
                para.Range("A6:Y15").Copy
                'Selection.Copy
                RG1.Activate
                ActiveSheet.Cells(line, 1).Select
                ActiveSheet.Paste Destination:=ActiveCell.Cells
            End If
        End If
        
        
        'para.Activate
        'para.Range("A6:Y15").Copy
        'Selection.Copy
        'RG1.Activate
        'ActiveSheet.Cells(1, 1).Select
        'ActiveSheet.Paste Destination:=ActiveSheet.Cells(1, 1)
        'ActiveCell.Rows
        'ActiveSheet.Cells(line, 1) = ActiveSheet.Rows.Cells(1, 1).Value
        'ActiveSheet.Cells(line + 1, 1) = ActiveSheet.Rows.Cells(2, 1).Value
        'ActiveSheet.Cells(line + 2, 1) = ActiveSheet.Rows.Cells(3, 1).Value
         ActiveSheet.Cells(line + 4, 1) = "Product Code = "
         string1 = "select code+' - '+Name as Data from itemmaster where code ='" & rsl!code & "'"
           
         rs1.Open string1, cnt, adOpenStatic, adLockReadOnly
         ActiveSheet.Cells(line + 4, 2).Formula = CStr(rs1!Data)
         ActiveSheet.Cells(line + 3, 4).Formula = " For the Month of " + Format(CDate(DTPSDate.Value), "MMM-YYYY")
         'ActiveSheet.Cells(line + 3, 6).formula = Format(CDate(DTPSDate.Value), "MM/YYYY")
         rs1.Close
         ActiveSheet.Cells(line + 4, 7).Formula = "Quality = "
         ActiveSheet.Cells(line + 4, 8).Formula = cmbquality.Text
         ActiveSheet.Cells(line + 4, 9).Formula = "Colour = "
         ActiveSheet.Cells(line + 4, 10).Formula = cmbcolour.Text

        ''' Header Pring Over '''
        
        Do While Not rs.EOF
            
            
            For f = 0 To rs.Fields.Count - 1
                .Cells(R, c + f).Formula = rs.Fields(f).Value
                'ActiveSheet.Rows.Cells(R, c + f).Select
                ''' Sum Total Manufactured Qty '''
                
                If c + f = 5 Then
                    sfield = sfield + rs.Fields(f).Value
                ElseIf c + f = 8 Then
                    hfield = hfield + rs.Fields(f).Value
                ElseIf c + f = 10 Then
                    efield = efield + rs.Fields(f).Value
                End If
                ''' End '''
            Next f
            rs.MoveNext
            R = R + 1
        Loop
        
        '.Rows(TargetCell.Cells(1, 1).Row).Font.Bold = True
        
         ctemp = ctemp
        
        ''' Total '''
        ActiveSheet.Rows.Cells(R + 1, 2).Value = "Total Manufactured Qty "
        ActiveSheet.Rows.Cells(R + 1, 2).Font.Bold = True
        ActiveSheet.Rows.Cells(R + 1, 5).Value = sfield
        ActiveSheet.Rows.Cells(R + 1, 5).Font.Bold = True
        ActiveSheet.Rows.Cells(R + 1, 8).Value = hfield
        ActiveSheet.Rows.Cells(R + 1, 8).Font.Bold = True
        ActiveSheet.Rows.Cells(R + 1, 10).Value = efield
        ActiveSheet.Rows.Cells(R + 1, 10).Font.Bold = True
        ''' Total End '''
        If rsl.EOF Then
        
        Else
            ActiveSheet.Rows.Cells(line + 47, 1).Select
            line = line + 47
            ActiveCell.PageBreak = xlPageBreakManual
            ''' Copy Header '''
            para.Activate
            para.Range("A6:Y15").Copy
            'Selection.Copy
            RG1.Activate
            ActiveSheet.Cells(line, 1).Select
            ActiveSheet.Paste Destination:=ActiveCell.Cells
        End If
                rowno = line + 3
        temp = "A" + CStr(line + 10)
        r1 = R
        ActiveSheet.Range(minv).Select
        incc = ActiveCell.Row
        Do While ActiveSheet.Rows.Cells(incc, 1).Value <> ""
        
          
            sqls = "SELECT DocDate,(case when subtype='RS' then srl else ' 'end)as Home,(case when subtype='XS' then srl else ' 'end)as export,isnull((select f002 from addonia where yearcode=stock.yearcode and type=stock.type and srl=stock.srl   and subtype=stock.subtype),' ') as ia  FROM Stock WHERE DocDate ='" & Format(CDate(ActiveCell.Rows.Value), "dd-mmm-yyyy") & "' AND (    Code = '1001') and (xquality='SUP') and (xcolours='S-White') GROUP BY DocDate,type,srl,subtype,yearcode, Code,xcolours,xquality ORDER BY DocDate"
        
            mIns.Open "SELECT DocDate,(case when subtype='RS' then srl else ' 'end)as Home,(case when subtype='XS' then srl else ' 'end)as export,isnull((select f002 from addonia where yearcode=stock.yearcode and type=stock.type and srl=stock.srl   and subtype=stock.subtype),' ') as ia  FROM Stock WHERE DocDate ='" & Format(CDate(ActiveCell.Rows.Value), "dd-mmm-yyyy") & "' AND (Code = '" & rsl!code & "') and (xquality='" & cmbquality.Text & "') and (xcolours='" & cmbcolour.Text & "') GROUP BY DocDate,type,srl,subtype,yearcode, Code,xcolours,xquality ORDER BY DocDate", cnt, adOpenStatic, adLockReadOnly
            'MsgBox mIns.RecordCount
            Do While mIns.EOF = False
                If mIns!home <> " " Then
                    ActiveSheet.Rows.Cells(incc, 22).Value = mIns!home
                ElseIf mIns!Export <> " " Then
                    ActiveSheet.Rows.Cells(incc, 23).Value = mIns!Export
                ElseIf mIns!ia <> " " Then
                    ActiveSheet.Rows.Cells(incc, 23).Value = mIns!ia
                End If
                mIns.MoveNext
            Loop
            incc = incc + 1
            ActiveSheet.Rows.Cells(incc, 1).Select
            mIns.Close
        Loop
   
   ''' RG - 23 - A PART 1  Register '''
   
ElseIf obrg23a1.Value = True Then
        
        If obgroup.Value = True Then
        
                        
                ''' Header Print '''
                'If rst.EOF Then
                
                'Else
                    ActiveSheet.Rows.Cells(line, 1).Select
                     If ActiveSheet.Rows.Cells(line, 1) = ActiveSheet.Rows.Cells(1, 1) Then
                ''' Copy Header '''
                        para.Activate
                        para.Range("A20:Q29").Copy
                        RG23AI.Activate
                        ActiveSheet.Cells(line, 1).Select
                        ActiveSheet.Paste Destination:=ActiveCell.Cells
                    End If
                'End If
                ''' Header Print Over '''
                
                ''' Opening Balance Print'''
                mrs1.Open " Select isnull(Sum(Qty),0) as Qty from Stock where Code in (select code from itemmaster where grp = '" & tcode & "') And DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Branch In ('" & cmbbranch.Text & "') And Left(Stock.Authorise,1) = 'A' And NotInStock=0 ", cnt, adOpenStatic, adLockReadOnly
                ActiveSheet.Range(temp).Select
                ActiveSheet.Rows.Cells(ActiveCell.Row - 1, 2).Formula = Format(CDate(DTPSDate.Value), "MM/DD/YYYY")
                ActiveSheet.Rows.Cells(ActiveCell.Row - 1, 3).Formula = "Opening Balance"
                ActiveSheet.Cells(ActiveCell.Row - 1, 4).Formula = Round(mrs1!Qty, 3)
                ActiveSheet.Cells(ActiveCell.Row - 1, 15).Formula = Round(mrs1!Qty, 3)
                sfield = Round(mrs1!Qty, 3)
        
                mrs1.Close
                ''' Opening Balance Print Over '''
                
                        
                Do While Not rs.EOF
                    
                    
                    For f = 0 To rs.Fields.Count - 1
                        .Cells(R, c + f).Formula = rs.Fields(f).Value
                        'ActiveSheet.Rows.Cells(R, c + f).Select
                        ''' Sum Total Manufactured Qty '''
                        
                        If c + f = 4 Then
                            sfield = sfield + rs.Fields(f).Value
                        'ElseIf c + f = 8 Then
                            'hfield = hfield + rs.Fields(f).Value
                        ElseIf c + f = 10 Then
                            efield = efield + rs.Fields(f).Value
                        End If
                        ''' End '''
                    Next f
                    rs.MoveNext
                    R = R + 1
                Loop
                
                
                ''' QTY Total '''
                ActiveSheet.Rows.Cells(R + 1, 2).Value = "Total Received Qty "
                ActiveSheet.Rows.Cells(R + 1, 2).Font.Bold = True
                ActiveSheet.Rows.Cells(R + 1, 4).Value = sfield
                ActiveSheet.Rows.Cells(R + 1, 4).Font.Bold = True
                'ActiveSheet.Rows.Cells(R + 1, 8).Value = hfield
                'ActiveSheet.Rows.Cells(R + 1, 8).Font.Bold = True
                ActiveSheet.Rows.Cells(R + 1, 10).Value = efield
                ActiveSheet.Rows.Cells(R + 1, 10).Font.Bold = True
                ''' QTY Total End '''
                
                ''' Header Repeat '''
                If rst.EOF Then
                
                Else
                    ActiveSheet.Rows.Cells(line + 47, 1).Select
                    line = line + 47
                    ActiveCell.PageBreak = xlPageBreakManual
                    ''' Copy Header '''
                    para.Activate
                    para.Range("A20:Q29").Copy
                    'Selection.Copy
                    RG23AI.Activate
                    ActiveSheet.Cells(line, 1).Select
                    ActiveSheet.Paste Destination:=ActiveCell.Cells
                End If
                ''' Header Repeat End '''
                
                rowno = line + 3
                temp = "A" + CStr(line + 10)
                ActiveSheet.Range(minv).Select
        
        ElseIf obname.Value = True Or obcode.Value = True Then

''''''''''''''''''''''''''''''''''''''''''''''''''''  If Product Group wise Print is True for Print '''''''''''''''''''''''''''''''''''''''''''''''''
                
                ''' Header Print '''
                If rsl.EOF Then
                
                Else
                    ActiveSheet.Rows.Cells(line, 1).Select
                     If ActiveSheet.Rows.Cells(line, 1).Formula = ActiveSheet.Rows.Cells(1, 1) Then
                        'line = line + 56
                        'ActiveCell.PageBreak = xlPageBreakManual
                        ''' Copy Header '''
                        para.Activate
                        para.Range("A20:Q29").Copy
                        'Selection.Copy
                        RG23AI.Activate
                        ActiveSheet.Cells(line, 1).Select
                        ActiveSheet.Paste Destination:=ActiveCell.Cells
                    End If
                End If

                ActiveSheet.Cells(line + 3, 1).Formula = "Product Code = "
                string1 = "select code+' - '+Name as Data from itemmaster where code ='" & rsl!code & "'"
           
                rs1.Open string1, cnt, adOpenStatic, adLockReadOnly
                ActiveSheet.Cells(line + 3, 2).Formula = CStr(rs1!Data)
                ActiveSheet.Cells(line + 3, 8).Formula = " For the Month of " + Format(CDate(DTPSDate.Value), "MMM-YYYY")
                'ActiveSheet.Cells(line + 3, 6).formula = Format(CDate(DTPSDate.Value), "MM/YYYY")
                rs1.Close
                'ActiveSheet.Cells(line + 4, 7).formula = "Quality = "
                'ActiveSheet.Cells(line + 4, 8).formula = cmbquality.Text
                'ActiveSheet.Cells(line + 4, 9).formula = "Colour = "
                'ActiveSheet.Cells(line + 4, 10).formula = cmbcolour.Text
                        
                
                ''' Header Print '''
                        
                'para.Activate
                'para.Range("AB11:AR16").Select
                'Selection.Copy
                'RG23AI.Activate
                'ActiveSheet.Cells(5, 1).Select
                'ActiveSheet.Paste Destination:=ActiveCell.Cells
                ''' Header Pring Over '''
                
                ''' Opening Balance Print'''
                mrs1.Open " Select isnull(Sum(Qty),0) as Qty from Stock where Code='" & rsl!code & "' And DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Branch In ('" & cmbbranch.Text & "') And Left(Stock.Authorise,1) = 'A' And NotInStock=0 ", cnt, adOpenStatic, adLockReadOnly
                ActiveSheet.Range(temp).Select
                ActiveSheet.Rows.Cells(ActiveCell.Row - 1, 2).Formula = Format(CDate(DTPSDate.Value), "MM/DD/YYYY")
                ActiveSheet.Rows.Cells(ActiveCell.Row - 1, 3).Formula = "Opening Balance"
                ActiveSheet.Cells(ActiveCell.Row - 1, 4).Formula = Round(mrs1!Qty, 3)
                ActiveSheet.Cells(ActiveCell.Row - 1, 15).Formula = Round(mrs1!Qty, 3)
                sfield = Round(mrs1!Qty, 3)
        
                mrs1.Close
                ''' Opening Balance Print Over '''
                Do While Not rs.EOF
                    
                    For f = 0 To rs.Fields.Count - 1
                        .Cells(R, c + f).Formula = rs.Fields(f).Value
                        ActiveSheet.Rows.Cells(R, c + f).Select
                        '''' Sum Total Manufactured Qty '''
                        If c + f = 4 Then
                            sfield = sfield + rs.Fields(f).Value
                        ElseIf c + f = 10 Then
                            hfield = hfield + rs.Fields(f).Value
                        'ElseIf c + f = 10 Then
                        '    efield = efield + rs.Fields(f).Value
                        End If
                        ''' End '''
                    Next f
                    rs.MoveNext
                    If obname.Value = True Then
                    
                    ElseIf obcode.Value = True Then
                        R = R + 1
                    End If
                Loop
                
                '.Rows(TargetCell.Cells(1, 1).Row).Font.Bold = True
                .Columns.Font.Size = 8
                 ctemp = ctemp
                
                .Rows("A:IV").AutoFit
                '.Columns("A:IV").AutoFit
                ''' Total '''
                ActiveSheet.Rows.Cells(R + 1, 2).Value = "Total Received Qty "
                ActiveSheet.Rows.Cells(R + 1, 2).Font.Bold = True
                ActiveSheet.Rows.Cells(R + 1, 4).Value = sfield
                ActiveSheet.Rows.Cells(R + 1, 4).Font.Bold = True
                ActiveSheet.Rows.Cells(R + 1, 10).Value = hfield
                ActiveSheet.Rows.Cells(R + 1, 10).Font.Bold = True
                'ActiveSheet.Rows.Cells(R + 1, 10).Value = efield
                'ActiveSheet.Rows.Cells(R + 1, 10).Font.Bold = True
                ''' Total End '''
                If rsl.EOF Then
                
                Else
                    ActiveSheet.Rows.Cells(line + 47, 1).Select
                    line = line + 47
                    ActiveCell.PageBreak = xlPageBreakManual
                    'RG1.Columns("X").PageBreak = xlPageBreakManual
                ''' Copy Header '''
                    para.Activate
                    para.Range("A20:Q29").Select
                    Selection.Copy
                    RG23AI.Activate
                    ActiveSheet.Cells(line, 1).Select
                End If
                    ActiveSheet.Paste Destination:=ActiveCell.Cells
                
                'temp = "A" + CStr(line + 6)
                ''' End Copy '''
                
                'ctemp = temp
                'temp = R + 5
                rowno = line + 3
                temp = "A" + CStr(line + 11)
                r1 = R
                 
                RG23AI.Range(minv).Select
                incc = ActiveCell.Row
                'Do While RG1.Rows.Cells(incc, 1).Value <> ""
                
                  
                'sqls = "SELECT DocDate,(case when subtype='RS' then srl else ' 'end)as Home,(case when subtype='XS' then srl else ' 'end)as export,isnull((select f002 from addonia where yearcode=stock.yearcode and type=stock.type and srl=stock.srl   and subtype=stock.subtype),' ') as ia  FROM Stock WHERE DocDate ='" & Format(CDate(ActiveCell.Rows.Value), "dd-mmm-yyyy") & "' AND (    Code = '1001') and (xquality='SUP') and (xcolours='S-White') GROUP BY DocDate,type,srl,subtype,yearcode, Code,xcolours,xquality ORDER BY DocDate"
            
                'mIns.Open "SELECT DocDate,(case when subtype='RS' then srl else ' 'end)as Home,(case when subtype='XS' then srl else ' 'end)as export,isnull((select f002 from addonia where yearcode=stock.yearcode and type=stock.type and srl=stock.srl   and subtype=stock.subtype),' ') as ia  FROM Stock WHERE DocDate ='" & Format(CDate(ActiveCell.Rows.Value), "dd-mmm-yyyy") & "' AND (Code = '" & rsl!code & "') and (xquality='" & cmbquality.Text & "') and (xcolours='" & cmbcolour.Text & "') GROUP BY DocDate,type,srl,subtype,yearcode, Code,xcolours,xquality ORDER BY DocDate", cnt, adOpenStatic, adLockReadOnly
                'MsgBox mIns.RecordCount
                'Do While mIns.EOF = False
                '    If mIns!home <> " " Then
                '        RG1.Rows.Cells(incc, 22).Value = mIns!home
                '    ElseIf mIns!Export <> " " Then
                '        RG1.Rows.Cells(incc, 23).Value = mIns!Export
                '    ElseIf mIns!ia <> " " Then
                '        RG1.Rows.Cells(incc, 23).Value = mIns!ia
                '    End If
                '    mIns.MoveNext
                'Loop
                incc = incc + 1
                ActiveSheet.Rows.Cells(incc, 1).Select
                'mIns.Close
                'Loop
                'mcount = ActiveCell.Row - rst.RecordCount
                'For Z = 1 To rst.RecordCount
                '    ActiveSheet.Rows.Cells(ActiveCell.Row - 1, 1) = Z
                ' Next



''''''''''''''''''''''''''''''''''''''''''''''''''''  If Product Group wise Print is True for Print '''''''''''''''''''''''''''''''''''''''''''''''''
        
        End If
        
'''  RG - 23 - A PART 1  Register END '''

'''  RG - 23 - C Part 1  Register '''
ElseIf obrg23c1.Value = True Then
        
        If obgroup.Value = True Then
        
                        
                ''' Header Print '''
                'If rst.EOF Then
                
                'Else
                    ActiveSheet.Rows.Cells(line, 1).Select
                     If ActiveSheet.Rows.Cells(line, 1) = ActiveSheet.Rows.Cells(1, 1) Then
                ''' Copy Header '''
                        para.Activate
                        para.Range("A48:w57").Copy
                        RG23CI.Activate
                        ActiveSheet.Cells(line, 1).Select
                        ActiveSheet.Paste Destination:=ActiveCell.Cells
                    End If
                'End If
                ''' Header Print Over '''
                
                ''' Opening Balance Print'''
                mrs1.Open " Select isnull(Sum(Qty),0) as Qty from Stock where Code in (select code from itemmaster where grp = '" & rsl!code & "') And DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Branch In ('" & cmbbranch.Text & "') And Left(Stock.Authorise,1) = 'A' And NotInStock=0 ", cnt, adOpenStatic, adLockReadOnly
                ActiveSheet.Range(temp).Select
                ActiveSheet.Rows.Cells(ActiveCell.Row - 1, 2) = Format(CDate(DTPSDate.Value), "MM/DD/YYYY")
                ActiveSheet.Rows.Cells(ActiveCell.Row - 1, 3) = "Opening Balance"
                ActiveSheet.Cells(ActiveCell.Row - 1, 5) = Round(mrs1!Qty, 4)
                ActiveSheet.Cells(ActiveCell.Row - 1, 20) = Round(mrs1!Qty, 4)
                sfield = Round(mrs1!Qty, 4)
        
                mrs1.Close
                ''' Opening Balance Print Over '''
                
                        
                Do While Not rs.EOF
                    
                    
                    For f = 0 To rs.Fields.Count - 1
                        .Cells(R, c + f).Formula = rs.Fields(f).Value
                        'ActiveSheet.Rows.Cells(R, c + f).Select
                        ''' Sum Total Manufactured Qty '''
                        
                        If c + f = 5 Then
                            sfield = sfield + rs.Fields(f).Value
                        'ElseIf c + f = 8 Then
                            'hfield = hfield + rs.Fields(f).Value
                        ElseIf c + f = 10 Then
                            efield = efield + rs.Fields(f).Value
                        End If
                        ''' End '''
                    Next f
                    rs.MoveNext
                    R = R + 1
                Loop
                
                
                ''' QTY Total '''
                ActiveSheet.Rows.Cells(R + 1, 2).Value = "Total Received Qty "
                ActiveSheet.Rows.Cells(R + 1, 2).Font.Bold = True
                ActiveSheet.Rows.Cells(R + 1, 5).Value = sfield
                ActiveSheet.Rows.Cells(R + 1, 5).Font.Bold = True
                'ActiveSheet.Rows.Cells(R + 1, 8).Value = hfield
                'ActiveSheet.Rows.Cells(R + 1, 8).Font.Bold = True
                ActiveSheet.Rows.Cells(R + 1, 10).Value = efield
                ActiveSheet.Rows.Cells(R + 1, 10).Font.Bold = True
                ''' QTY Total End '''
                
                ''' Header Repeat '''
                If rst.EOF Then
                
                Else
                    ActiveSheet.Rows.Cells(line + 47, 1).Select
                    line = line + 47
                    ActiveCell.PageBreak = xlPageBreakManual
                    ''' Copy Header '''
                    para.Activate
                    para.Range("A48:w58").Copy
                    'Selection.Copy
                    RG23AI.Activate
                    ActiveSheet.Cells(line, 1).Select
                    ActiveSheet.Paste Destination:=ActiveCell.Cells
                End If
                ''' Header Repeat End '''
                
                rowno = line + 3
                temp = "A" + CStr(line + 10)
                ActiveSheet.Range(minv).Select
        
        ElseIf obname.Value = True Or obcode.Value = True Then

''''''''''''''''''''''''''''''''''''''''''''''''''''  If Product Group wise Print is True for Print '''''''''''''''''''''''''''''''''''''''''''''''''
                
                ''' Header Print '''
                If rsl.EOF Then
                
                Else
                    ActiveSheet.Rows.Cells(line, 1).Select
                     If ActiveSheet.Rows.Cells(line, 1) = ActiveSheet.Rows.Cells(1, 1) Then
                        'line = line + 56
                        'ActiveCell.PageBreak = xlPageBreakManual
                        ''' Copy Header '''
                        para.Activate
                        para.Range("A47:W58").Copy
                        'Selection.Copy
                        RG23CI.Activate
                        ActiveSheet.Cells(line, 1).Select
                        ActiveSheet.Paste Destination:=ActiveCell.Cells
                    End If
                End If

                ActiveSheet.Cells(line + 3, 1) = "Product Code = "
                string1 = "select code+' - '+Name as Data from itemmaster where code ='" & rsl!code & "'"
           
                rs1.Open string1, cnt, adOpenStatic, adLockReadOnly
                ActiveSheet.Cells(line + 3, 2) = CStr(rs1!Data)
                ActiveSheet.Cells(line + 3, 8) = " For the Month of " + Format(CDate(DTPSDate.Value), "MMM-YYYY")
                'ActiveSheet.Cells(line + 3, 6) = Format(CDate(DTPSDate.Value), "MM/YYYY")
                rs1.Close
                'ActiveSheet.Cells(line + 4, 7) = "Quality = "
                'ActiveSheet.Cells(line + 4, 8) = cmbquality.Text
                'ActiveSheet.Cells(line + 4, 9) = "Colour = "
                'ActiveSheet.Cells(line + 4, 10) = cmbcolour.Text
                        
                
                ''' Header Print '''
                        
                'para.Activate
                'para.Range("AB11:AR16").Select
                'Selection.Copy
                'RG23AI.Activate
                'ActiveSheet.Cells(5, 1).Select
                'ActiveSheet.Paste Destination:=ActiveCell.Cells
                ''' Header Pring Over '''
                
                ''' Opening Balance Print'''
                mrs1.Open " Select isnull(Sum(Qty),0) as Qty from Stock where Code='" & rsl!code & "' And DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Branch In ('" & cmbbranch.Text & "') And Left(Stock.Authorise,1) = 'A' And NotInStock=0 ", cnt, adOpenStatic, adLockReadOnly
                ActiveSheet.Range(temp).Select
                ActiveSheet.Rows.Cells(ActiveCell.Row - 1, 2) = Format(CDate(DTPSDate.Value), "MM/DD/YYYY")
                ActiveSheet.Rows.Cells(ActiveCell.Row - 1, 3) = "Opening Balance"
                ActiveSheet.Cells(ActiveCell.Row - 1, 4) = Round(mrs1!Qty, 3)
                ActiveSheet.Cells(ActiveCell.Row - 1, 15) = Round(mrs1!Qty, 3)
                sfield = Round(mrs1!Qty, 3)
        
                mrs1.Close
                ''' Opening Balance Print Over '''
                Do While Not rs.EOF
                    
                    For f = 0 To rs.Fields.Count - 1
                        .Cells(R, c + f).Formula = rs.Fields(f).Value
                        ActiveSheet.Rows.Cells(R, c + f).Select
                        '''' Sum Total Manufactured Qty '''
                        If c + f = 4 Then
                            sfield = sfield + rs.Fields(f).Value
                        ElseIf c + f = 10 Then
                            hfield = hfield + rs.Fields(f).Value
                        'ElseIf c + f = 10 Then
                        '    efield = efield + rs.Fields(f).Value
                        End If
                        ''' End '''
                    Next f
                    rs.MoveNext
                    If obname.Value = True Then
                    
                    ElseIf obcode.Value = True Then
                        R = R + 1
                    End If
                Loop
                
                '.Rows(TargetCell.Cells(1, 1).Row).Font.Bold = True
                .Columns.Font.Size = 8
                 ctemp = ctemp
                
                .Rows("A:IV").AutoFit
                '.Columns("A:IV").AutoFit
                ''' Total '''
                ActiveSheet.Rows.Cells(R + 1, 2).Value = "Total Received Qty "
                ActiveSheet.Rows.Cells(R + 1, 2).Font.Bold = True
                ActiveSheet.Rows.Cells(R + 1, 4).Value = sfield
                ActiveSheet.Rows.Cells(R + 1, 4).Font.Bold = True
                ActiveSheet.Rows.Cells(R + 1, 10).Value = hfield
                ActiveSheet.Rows.Cells(R + 1, 10).Font.Bold = True
                'ActiveSheet.Rows.Cells(R + 1, 10).Value = efield
                'ActiveSheet.Rows.Cells(R + 1, 10).Font.Bold = True
                ''' Total End '''
                If rsl.EOF Then
                
                Else
                    ActiveSheet.Rows.Cells(line + 47, 1).Select
                    line = line + 47
                    ActiveCell.PageBreak = xlPageBreakManual
                    'RG1.Columns("X").PageBreak = xlPageBreakManual
                ''' Copy Header '''
                    para.Activate
                    para.Range("A48:Q57").Select
                    Selection.Copy
                    RG23CI.Activate
                    ActiveSheet.Cells(line, 1).Select
                End If
                    ActiveSheet.Paste Destination:=ActiveCell.Cells
                
                'temp = "A" + CStr(line + 6)
                ''' End Copy '''
                
                'ctemp = temp
                'temp = R + 5
                rowno = line + 3
                temp = "A" + CStr(line + 11)
                r1 = R
                 
                RG23CI.Range(minv).Select
                incc = ActiveCell.Row
                'Do While RG1.Rows.Cells(incc, 1).Value <> ""
                
                  
                'sqls = "SELECT DocDate,(case when subtype='RS' then srl else ' 'end)as Home,(case when subtype='XS' then srl else ' 'end)as export,isnull((select f002 from addonia where yearcode=stock.yearcode and type=stock.type and srl=stock.srl   and subtype=stock.subtype),' ') as ia  FROM Stock WHERE DocDate ='" & Format(CDate(ActiveCell.Rows.Value), "dd-mmm-yyyy") & "' AND (    Code = '1001') and (xquality='SUP') and (xcolours='S-White') GROUP BY DocDate,type,srl,subtype,yearcode, Code,xcolours,xquality ORDER BY DocDate"
            
                'mIns.Open "SELECT DocDate,(case when subtype='RS' then srl else ' 'end)as Home,(case when subtype='XS' then srl else ' 'end)as export,isnull((select f002 from addonia where yearcode=stock.yearcode and type=stock.type and srl=stock.srl   and subtype=stock.subtype),' ') as ia  FROM Stock WHERE DocDate ='" & Format(CDate(ActiveCell.Rows.Value), "dd-mmm-yyyy") & "' AND (Code = '" & rsl!code & "') and (xquality='" & cmbquality.Text & "') and (xcolours='" & cmbcolour.Text & "') GROUP BY DocDate,type,srl,subtype,yearcode, Code,xcolours,xquality ORDER BY DocDate", cnt, adOpenStatic, adLockReadOnly
                'MsgBox mIns.RecordCount
                'Do While mIns.EOF = False
                '    If mIns!home <> " " Then
                '        RG1.Rows.Cells(incc, 22).Value = mIns!home
                '    ElseIf mIns!Export <> " " Then
                '        RG1.Rows.Cells(incc, 23).Value = mIns!Export
                '    ElseIf mIns!ia <> " " Then
                '        RG1.Rows.Cells(incc, 23).Value = mIns!ia
                '    End If
                '    mIns.MoveNext
                'Loop
                incc = incc + 1
                ActiveSheet.Rows.Cells(incc, 1).Select
                'mIns.Close
                'Loop
                'mcount = ActiveCell.Row - rst.RecordCount
                'For Z = 1 To rst.RecordCount
                '    ActiveSheet.Rows.Cells(ActiveCell.Row - 1, 1) = Z
                ' Next



''''''''''''''''''''''''''''''''''''''''''''''''''''  If Product Group wise Print is True for Print '''''''''''''''''''''''''''''''''''''''''''''''''
        
        End If
        
'''  RG - 23 - C PART 1  Register END '''

'''  Personel Account Ledger '''
ElseIf obpla.Value = True Then
              
                     ActiveSheet.Rows.Cells(line, 1).Select
                     If ActiveSheet.Rows.Cells(line, 1) = ActiveSheet.Rows.Cells(1, 1) Then
                ''' Copy Header '''
                        para.Activate
                        para.Range("A62:W64").Copy
                        PLA.Activate
                        ActiveSheet.Cells(line + 5, 1).Select
                        ActiveSheet.Paste Destination:=ActiveCell.Cells
                    End If
                'End If
                ''' Header Print Over '''
                
                ''' Opening Balance Print'''
                'mrs1.Open " Select isnull(Sum(Qty),0) as Qty from Stock where Code in (select code from itemmaster where grp = '" & tcode & "') And DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Branch In ('" & cmbbranch.Text & "') And Left(Stock.Authorise,1) = 'A' And NotInStock=0 ", cnt, adOpenStatic, adLockReadOnly
                'ActiveSheet.Range(temp).Select
                'ActiveSheet.Rows.Cells(ActiveCell.Row - 1, 2).Formula = Format(CDate(DTPSDate.Value), "MM/DD/YYYY")
                'ActiveSheet.Rows.Cells(ActiveCell.Row - 1, 3).Formula = "Opening Balance"
                'ActiveSheet.Cells(ActiveCell.Row - 1, 4).Formula = Round(mrs1!Qty, 3)
                'ActiveSheet.Cells(ActiveCell.Row - 1, 15).Formula = Round(mrs1!Qty, 3)
                'sfield = Round(mrs1!Qty, 3)
        
                'mrs1.Close
                ''' Opening Balance Print Over '''
                
                        
                Do While Not rs.EOF
                    
                    
                    For f = 0 To 5
                        .Cells(R, c + f).Formula = rs.Fields(f).Value
                        
                        'ActiveSheet.Rows.Cells(R, c + f).Select
                        ''' Sum Total Manufactured Qty '''
                        
                        
                    Next f
                    If rs.Fields(5).Value = "000009999" Then
                            
                    End If

                    rs.MoveNext
                    R = R + 1
                Loop
                
                
                ''' QTY Total '''
                'ActiveSheet.Rows.Cells(R + 1, 2).Value = "Total Received Qty "
                'ActiveSheet.Rows.Cells(R + 1, 2).Font.Bold = True
                'ActiveSheet.Rows.Cells(R + 1, 4).Value = sfield
                'ActiveSheet.Rows.Cells(R + 1, 4).Font.Bold = True
                'ActiveSheet.Rows.Cells(R + 1, 8).Value = hfield
                'ActiveSheet.Rows.Cells(R + 1, 8).Font.Bold = True
                'ActiveSheet.Rows.Cells(R + 1, 10).Value = efield
                'ActiveSheet.Rows.Cells(R + 1, 10).Font.Bold = True
                ''' QTY Total End '''
                
                ''' Header Repeat '''
                If rst.EOF Then
                
                Else
                    ActiveSheet.Rows.Cells(line + 47, 1).Select
                    line = line + 47
                    ActiveCell.PageBreak = xlPageBreakManual
                    ''' Copy Header '''
                    para.Activate
                    para.Range("A20:Q29").Copy
                    'Selection.Copy
                    RG23AI.Activate
                    ActiveSheet.Cells(line, 1).Select
                    ActiveSheet.Paste Destination:=ActiveCell.Cells
                End If
                ''' Header Repeat End '''
                
                rowno = line + 3
                temp = "A" + CStr(line + 10)
                
ElseIf obpla.Value = True Then







End If
  End With
    With Application
        .StatusBar = False
        .Calculation = xlCalculationManual
        .ScreenUpdating = True
    End With

End Sub
Private Sub CmdExecute_Click()
Dim sqlstr As String
Dim R As Long
'Dim tcode As String
temp = "A11"
rowno = 1

ActiveSheet.ResetAllPageBreaks
If obRG1.Value = True Then
    rsl.CursorLocation = adUseClient
    rst.CursorLocation = adUseClient
    If obcode.Value = True Then
        tcode = Mid(cmbcode.Text, 1, 4)
        '
        rsl.Open "select code from itemmaster where code ='" & tcode & "' order by code", cnt, adOpenDynamic, adLockOptimistic
        'MsgBox rsl.RecordCount
    ElseIf obtariff.Value = True Then
        rsl.Open " Select code from itemmaster where tariff ='" & cmbcode.Text & "' order by code", cnt, adOpenStatic, adLockReadOnly
    ElseIf obname.Value = True Then
        sqlstr = "select code from itemmaster where name='" & cmbcode.Text & "'"
        rst.Open sqlstr, cnt, adOpenDynamic, adLockOptimistic
        'MsgBox rst.RecordCount
        tcode = rst!code
        rst.Close
        sqlstr = "select code from itemmaster where grp = '" & tcode & "' order by code "
        rsl.Open sqlstr, cnt, adOpenDynamic, adLockOptimistic
       'MsgBox rsl.RecordCount
    
    End If
    
    'ActiveSheet.Cells(1, 1) = cmbcomp.Text
    'ActiveSheet.Cells(2, 1) = "Form RG.1 Daily Stock Register"
    'ActiveSheet.Cells(3, 1) = " "

    line = 1
    Do While Not rsl.EOF
        For R = 0 To rsl.RecordCount - 1
            temp1 = rsl!code
            'On Error Resume Next
            If obname.Value = True Then
                sqlstring = " SELECT DocDate,0 as packedopening ,isnull((SELECT SUM(qty) FROM stock AS a"
                sqlstring = sqlstring + " WHERE code = stock.code AND docdate < stock.docdate and xcolours=stock.xcolours and xquality=stock.xquality),0) AS opening,0 as Packed, SUM(CASE WHEN subtype = 'MP' AND qty > 0 THEN qty ELSE 0 END)"
                sqlstring = sqlstring + " AS [Manufacturing Qty],0 as mpacked,(isnull((SELECT SUM(qty) FROM stock AS a  WHERE code = stock.code AND docdate < stock.docdate and xcolours=stock.xcolours and xquality=stock.xquality),0)+SUM(CASE WHEN subtype = 'MP' AND qty > 0 THEN qty ELSE 0 END)) as Total, SUM(CASE WHEN subtype = 'RS' THEN qty * - 1 ELSE 0 END) AS [For Home Comsumption],SUM(CASE WHEN subtype = 'RS' THEN amt * - 1 ELSE 0 END) as TValue,"
                sqlstring = sqlstring + " SUM(CASE WHEN subtype in ('XS','IA') THEN qty * - 1 ELSE 0 END) AS [For Export Under Claim or Rebate],SUM(CASE WHEN subtype = 'XS' THEN amt * - 1 ELSE 0 END) as evalue,"
                sqlstring = sqlstring + " 0 as EUBTOTAL,0 as WUBTOTAL,0 as pTotal,0 as QTotal,isnull((select top 1 excrate from stockexcise where subtype in ('RS','XS') and docdate=stock.docdate and code=stock.code),0) as excrate,"
                sqlstring = sqlstring + " isnull((SUM(CASE WHEN subtype = 'RS' THEN amt * - 1 ELSE 0 END)*(select top 1 excrate from stockexcise where subtype in ('RS','XS') and docdate=stock.docdate and code=stock.code and xcolours=stock.xcolours and xquality=stock.xquality)/100),0) as excamt,isnull((SUM(CASE WHEN subtype = 'RS' THEN amt * - 1 ELSE 0 END)*(select top 1 cess from stockexcise where subtype in ('RS','XS') and docdate=stock.docdate and code=stock.code and xcolours=stock.xcolours and xquality=stock.xquality)/100),0) as edcess,isnull((SUM(CASE WHEN subtype = 'RS' THEN amt * - 1 ELSE 0 END)*(select top 1 shecess from stockexcise where subtype in ('RS','XS') and docdate=stock.docdate and code=stock.code )/100),0) as shecess,(SELECT SUM(qty) FROM stock AS a WHERE code = stock.code AND docdate <= stock.docdate and xcolours=stock.xcolours and xquality=stock.xquality) AS [Closing Balance]"
                sqlstring = sqlstring + " ,0 as BPacked,' ' as invoiceno,' ' as remark,' ' as a  ,' ' as sign"
                sqlstring = sqlstring + " FROM Stock WHERE (DocDate BETWEEN '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) AND (    Code = '" & temp1 & "') and store=substring('" & cmbstore.Text & "',1,6) and (xquality='" & cmbquality.Text & "') and (xcolours='" & cmbcolour.Text & "') "
                sqlstring = sqlstring + " GROUP BY DocDate, Code,xcolours,xquality ORDER BY DocDate"
                rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
            ElseIf obtariff.Value = True Then
                sqlstring = " SELECT DocDate,0 as packedopening ,isnull((SELECT SUM(qty) FROM stock AS a"
                sqlstring = sqlstring + " WHERE code = stock.code AND docdate < stock.docdate ),0) AS opening,0 as Packed, SUM(CASE WHEN subtype = 'MP' AND qty > 0 THEN qty ELSE 0 END)"
                sqlstring = sqlstring + " AS [Manufacturing Qty],0 as mpacked,(isnull((SELECT SUM(qty) FROM stock AS a  WHERE code = stock.code AND docdate < stock.docdate ),0)+SUM(CASE WHEN subtype = 'MP' AND qty > 0 THEN qty ELSE 0 END)) as Total, SUM(CASE WHEN subtype = 'RS' THEN qty * - 1 ELSE 0 END) AS [For Home Comsumption],SUM(CASE WHEN subtype = 'RS' THEN amt * - 1 ELSE 0 END) as TValue,"
                sqlstring = sqlstring + " SUM(CASE WHEN subtype in ('XS','IA') THEN qty * - 1 ELSE 0 END) AS [For Export Under Claim or Rebate],SUM(CASE WHEN subtype = 'XS' THEN amt * - 1 ELSE 0 END) as evalue,"
                sqlstring = sqlstring + " 0 as EUBTOTAL,0 as WUBTOTAL,0 as pTotal,0 as QTotal,isnull((select top 1 excrate from stockexcise where subtype in ('RS','XS') and docdate=stock.docdate and code=stock.code),0) as excrate,"
                sqlstring = sqlstring + " isnull((SUM(CASE WHEN subtype = 'RS' THEN amt * - 1 ELSE 0 END)*(select top 1 excrate from stockexcise where subtype in ('RS','XS') and docdate=stock.docdate and code=stock.code)/100),0) as excamt,isnull((SUM(CASE WHEN subtype = 'RS' THEN amt * - 1 ELSE 0 END)*(select top 1 cess from stockexcise where subtype in ('RS','XS') and docdate=stock.docdate and code=stock.code )/100),0) as edcess,isnull((SUM(CASE WHEN subtype = 'RS' THEN amt * - 1 ELSE 0 END)*(select top 1 shecess from stockexcise where subtype in ('RS','XS') and docdate=stock.docdate and code=stock.code )/100),0)  as shecess,(SELECT SUM(qty) FROM stock AS a WHERE code = stock.code AND docdate <= stock.docdate ) AS [Closing Balance]"
                sqlstring = sqlstring + " ,0 as BPacked,' ' as invoiceno,' ' as remark,' ' as a  ,' ' as sign"
                sqlstring = sqlstring + " FROM Stock WHERE (DocDate BETWEEN '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) AND (code = '" & temp1 & "') and store=substring('" & cmbstore.Text & "',1,6)"
                sqlstring = sqlstring + " GROUP BY DocDate, Code ORDER BY DocDate"
                rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
               ' rst.Open "select code from itemmaster where name='" & cmbcode.Text & "' order by code", cnt, adOpenDynamic, adLockOptimistic
                'temp = rst!code
                'rst.Close
                'sqlstring = " SELECT DocDate,0 as packedopening ,isnull((SELECT SUM(qty) FROM stock AS a"
                'sqlstring = sqlstring + " WHERE code = stock.code AND docdate < stock.docdate),0) AS opening,0 as Packed, SUM(CASE WHEN subtype = 'MP' AND qty > 0 THEN qty ELSE 0 END)"
                'sqlstring = sqlstring + " AS [Manufacturing Qty],0 as mpacked,(isnull((SELECT SUM(qty) FROM stock AS a  WHERE code = stock.code AND docdate < stock.docdate),0)+SUM(CASE WHEN subtype = 'MP' AND qty > 0 THEN qty ELSE 0 END)) as Total, SUM(CASE WHEN subtype = 'RS' THEN qty * - 1 ELSE 0 END) AS [For Home Comsumption],SUM(CASE WHEN subtype = 'RS' THEN amt * - 1 ELSE 0 END) as TValue,"
                'sqlstring = sqlstring + " SUM(CASE WHEN subtype = 'XS' THEN qty * - 1 ELSE 0 END) AS [For Export Under Claim or Rebate],SUM(CASE WHEN subtype = 'XS' THEN amt * - 1 ELSE 0 END) as evalue,"
                'sqlstring = sqlstring + " 0 as EUBTOTAL,0 as WUBTOTAL,0 as pTotal,0 as QTotal,isnull((select top 1 excrate from stockexcise where subtype in ('RS','XS') and docdate=stock.docdate and code=stock.code),0) as excrate,"
                'sqlstring = sqlstring + " isnull((select sum(excamt) from stockexcise where subtype in ('RS','XS') and docdate=stock.docdate and code=stock.code),0) as excamt,(SELECT SUM(qty) FROM stock AS a WHERE code = stock.code AND docdate <= stock.docdate) AS [Closing Balance]"
                'sqlstring = sqlstring + " FROM Stock WHERE (DocDate BETWEEN '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) AND (Code = '" & temp1 & "') and (xquality='" & cmbquality.Text & "') and (xcolours='" & cmbcolour.Text & "')"
                'sqlstring = sqlstring + " GROUP BY DocDate, Code ORDER BY DocDate"
                
                'rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
            ElseIf obcode.Value = True Then
                sqlstring = " SELECT DocDate,0 as packedopening ,isnull((SELECT SUM(qty) FROM stock AS a"
                sqlstring = sqlstring + " WHERE code = stock.code AND docdate < stock.docdate and xcolours=stock.xcolours and xquality=stock.xquality),0) AS opening,0 as Packed, SUM(CASE WHEN subtype = 'MP' AND qty > 0 THEN qty ELSE 0 END)"
                sqlstring = sqlstring + " AS [Manufacturing Qty],0 as mpacked,(isnull((SELECT SUM(qty) FROM stock AS a  WHERE code = stock.code AND docdate < stock.docdate and xcolours=stock.xcolours and xquality=stock.xquality),0)+SUM(CASE WHEN subtype = 'MP' AND qty > 0 THEN qty ELSE 0 END)) as Total, SUM(CASE WHEN subtype = 'RS' THEN qty * - 1 ELSE 0 END) AS [For Home Comsumption],SUM(CASE WHEN subtype = 'RS' THEN amt * - 1 ELSE 0 END) as TValue,"
                sqlstring = sqlstring + " SUM(CASE WHEN subtype in ('XS','IA') THEN qty * - 1 ELSE 0 END) AS [For Export Under Claim or Rebate],SUM(CASE WHEN subtype = 'XS' THEN amt * - 1 ELSE 0 END) as evalue,"
                sqlstring = sqlstring + " 0 as EUBTOTAL,0 as WUBTOTAL,0 as pTotal,0 as QTotal,isnull((select top 1 excrate from stockexcise where subtype in ('RS','XS') and docdate=stock.docdate and code=stock.code),0) as excrate,"
                sqlstring = sqlstring + " isnull((SUM(CASE WHEN subtype = 'RS' THEN amt * - 1 ELSE 0 END)*(select top 1 excrate from stockexcise where subtype in ('RS','XS') and docdate=stock.docdate and code=stock.code and xcolours=stock.xcolours and xquality=stock.xquality)/100),0) as excamt,isnull((SUM(CASE WHEN subtype = 'RS' THEN amt * - 1 ELSE 0 END)*(select top 1 cess from stockexcise where subtype in ('RS','XS') and docdate=stock.docdate and code=stock.code and xcolours=stock.xcolours and xquality=stock.xquality)/100),0) as edcess,isnull((SUM(CASE WHEN subtype = 'RS' THEN amt * - 1 ELSE 0 END)*(select top 1 shecess from stockexcise where subtype in ('RS','XS') and docdate=stock.docdate and code=stock.code )/100),0) as shecess,(SELECT SUM(qty) FROM stock AS a WHERE code = stock.code AND docdate <= stock.docdate and xcolours=stock.xcolours and xquality=stock.xquality) AS [Closing Balance]"
                sqlstring = sqlstring + " ,0 as BPacked,' ' as invoiceno,' ' as remark,' ' as a  ,' ' as sign"
                sqlstring = sqlstring + " FROM Stock WHERE (DocDate BETWEEN '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) AND (    Code = '" & temp1 & "') and (xquality='" & cmbquality.Text & "') and (xcolours='" & cmbcolour.Text & "') "
                sqlstring = sqlstring + " GROUP BY DocDate, Code,xcolours,xquality ORDER BY DocDate"
                rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic

            End If
            minv = temp
            If Chkblank.Value = True Then
                RS2WS rst, Range(temp)
                rst.Close
                rsl.MoveNext
            Else
                If rst.EOF <> True Then
                    RS2WS rst, Range(temp)
                    rst.Close
                    rsl.MoveNext
                Else
                    rst.Close
                    rsl.MoveNext
                End If
            End If
        Next
    Loop
    rsl.Close
    ActiveSheet.Columns.Font.Size = 8
    'ActiveSheet.Rows("A:IV").AutoFit
    RG1.PageSetup.PaperSize = xlPaperA4
    RG1.PageSetup.Zoom = 90
    frmRegisters.Hide
    
                                  '''' RG - 23 - A PART 1  Register ''''

ElseIf obrg23a1.Value = True Then
    
    If obgroup.Value = True Then
        temp = "A12"
        'Clear Page Breaks
         ActiveSheet.ResetAllPageBreaks
         rsl.CursorLocation = adUseClient
         rst.CursorLocation = adUseClient
           
         If obcode.Value = True Then
            tcode = cmbcode.Text        '
            rsl.Open "select code from itemmaster where code ='" & tcode & "' order by code", cnt, adOpenDynamic, adLockOptimistic
            '   MsgBox rsl.RecordCount
         ElseIf obgroup.Value = True Then
            tcode = cmbcode.Text
            rsl.Open "select code from itemmaster where name ='" & tcode & "' order by code", cnt, adOpenDynamic, adLockOptimistic
         ElseIf obname.Value = True Then
            sqlstr = "select code from itemmaster where name='" & cmbcode.Text & "'"
            rst.Open sqlstr, cnt, adOpenDynamic, adLockOptimistic
           'MsgBox rst.RecordCount
            tcode = rst!code
            rst.Close
         End If
         line = 1
         If obgroup.Value = True Then
            sqlstring = "Select ' 'as code,stock.docdate,(select name from itemmaster where code=stock.code) name ,(case when stock.qty>0 then stock.qty else 0 end) as qtyreceived ,(case when stock.qty>0 then stock.srl else 0 end) as billno,' ' as asscodeno,(select name from master where code=stock.party) as Party, ' ' as range,"
            sqlstring = sqlstring + " (case when stock.qty<0 then stock.srl else 0 end) as noteno,round((case when stock.qty<0 then abs(stock.qty) else 0 end),3) as qtyissue,' ' as a,0 as b,' '  as c,0 as d,round((SELECT SUM(qty) FROM stock AS a WHERE code = stock.code AND docdate <= stock.docdate ),3) AS [Closing Balance], ' ' as e,' ' as f From Stock Where  Stock.Branch = '" & cmbbranch.Text & "'  And Stock.ExciseAs > 0  And Stock.SubType In('IC','OC','FS' "
            sqlstring = sqlstring + " ,'PR','RP','CP','IM','NP') and stock.Code In (select code from itemmaster where grp = '" & rsl!code & "') And "
            sqlstring = sqlstring + " (stock.DocDate BETWEEN '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And Left(Stock.Authorise,1) = 'A' And Stock.NotInStock=0 Order By Stock.DocDate,Case When Stock.Qty>0 then 0 Else 1"
            sqlstring = sqlstring + " End,Stock.SubType,Stock.Type,Stock.Srl"
            rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
         ElseIf obname.Value = True Then
            sqlstring = "Select ' 'as code,stock.docdate,(select name from itemmaster where code=stock.code) name ,(case when stock.qty>0 then stock.qty else 0 end) as qtyreceived ,(case when stock.qty>0 then stock.srl else 0 end) as billno,' ' as asscodeno,(select name from master where code=stock.party) as Party, ' ' as range,"
            sqlstring = sqlstring + " (case when stock.qty<0 then stock.srl else 0 end) as noteno,round((case when stock.qty<0 then abs(stock.qty) else 0 end),3) as qtyissue,' ' as a,0 as b,' '  as c,0 as d,round((SELECT SUM(qty) FROM stock AS a WHERE code = stock.code AND docdate <= stock.docdate ),3) AS [Closing Balance], ' ' as e,' ' as f From Stock Where  Stock.Branch = '" & cmbbranch.Text & "'  And Stock.ExciseAs > 0  And Stock.SubType In('IC','OC','FS' "
            sqlstring = sqlstring + " ,'PR','RP','CP','IM','CS','US','NP') and stock.Code In (select code from itemmaster where grp = '" & tcode & "' ) And "
            sqlstring = sqlstring + " (stock.DocDate BETWEEN '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And Left(Stock.Authorise,1) = 'A' And Stock.NotInStock=0 Order By Stock.DocDate,Case When Stock.Qty>0 then 0 Else 1"
            sqlstring = sqlstring + " End,Stock.SubType,Stock.Type,Stock.Srl"
            rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
         End If
                                
         minv = temp
         If Chkblank.Value = True Then
            RS2WS rst, Range(temp)
            rst.Close
            rsl.MoveNext
         Else
            If rst.EOF <> True Then
                RS2WS rst, Range(temp)
                rst.Close
                rsl.MoveNext
            Else
                rst.Close
                rsl.MoveNext
            End If
          End If
          rsl.Close
          ActiveSheet.Columns.Font.Size = 8
          ActiveSheet.PageSetup.Orientation = xlLandscape
          ActiveSheet.PageSetup.PaperSize = xlPaperA4
          ActiveSheet.PageSetup.Zoom = 90
          frmRegisters.Hide
    
    ElseIf obname.Value = True Or obcode.Value = True Then
            
''''''''''''''''''''''''''''''''''''''''''''''''''''  If Product Group wise Print is True '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
        temp = "A12"
       'Clear Page Breaks
        ActiveSheet.ResetAllPageBreaks
        rsl.CursorLocation = adUseClient
        rst.CursorLocation = adUseClient
            
        If obcode.Value = True Then
            tcode = cmbcode.Text        '
            rsl.Open "select code from itemmaster where code ='" & tcode & "' order by code", cnt, adOpenDynamic, adLockOptimistic
            'MsgBox rsl.RecordCount
        ElseIf obgroup.Value = True Then
            tcode = cmbcode.Text
            rsl.Open "select code from itemmaster where name ='" & tcode & "' order by code", cnt, adOpenDynamic, adLockOptimistic
        ElseIf obname.Value = True Then
            sqlstr = "select code from itemmaster where name='" & cmbcode.Text & "'"
            rst.Open sqlstr, cnt, adOpenDynamic, adLockOptimistic
            'MsgBox rst.RecordCount
            tcode = rst!code
            rst.Close
            sqlstr = "select code from itemmaster where grp = '" & tcode & "' and tariff <>' ' order by code "
            rsl.Open sqlstr, cnt, adOpenDynamic, adLockOptimistic
            'MsgBox rsl.RecordCount
        End If
            
        line = 1
        Do While Not rsl.EOF
            For R = 0 To rsl.RecordCount - 1
                temp1 = rsl!code
                ActiveSheet.Cells(line + 3, 1) = "Product Code = "
                string1 = "select code+' - '+Name as Data from itemmaster where code ='" & rsl!code & "'"
                rs1.Open string1, cnt, adOpenStatic, adLockReadOnly
                ActiveSheet.Cells(line + 3, 2) = CStr(rs1!Data)
                rs1.Close
                If obname.Value = True Or obcode.Value = True Then
                    sqlstring = "Select ' ' as code,stock.docdate,isnull((select name from itemmaster where code=stock.code),' ') as name ,(case when stock.qty>0 then stock.qty else 0 end) as qtyreceived ,(case when stock.qty>0 then stock.srl else 0 end) as billno,' ' as asscodeno,isnull((select name from master where code=stock.party),' ') as Party, ' ' as range,"
                    sqlstring = sqlstring + " (case when stock.qty<0 then stock.srl else 0 end) as noteno,round((case when stock.qty<0 then abs(stock.qty) else 0 end),3) as qtyissue,' ' as a,0 as b,' '  as c,0 as d,round((SELECT SUM(qty) FROM stock AS a WHERE code = stock.code AND docdate <= stock.docdate ),3) AS [Closing Balance], ' ' as e,' ' as f From Stock Where  Stock.Branch = '" & cmbbranch.Text & "'  And Stock.ExciseAs > 0  And Stock.SubType In('IC','OC','FS' "
                    sqlstring = sqlstring + " ,'IS','MB','MP','PR','RP','CP','IM','CS','US','XS','RS','GT','NS','NP') and stock.Code In ('" & temp1 & "') And "
                    sqlstring = sqlstring + " (stock.DocDate BETWEEN '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And Left(Stock.Authorise,1) = 'A' And Stock.NotInStock=0 Order By Stock.DocDate,Case When Stock.Qty>0 then 0 Else 1"
                    sqlstring = sqlstring + " End,Stock.SubType,Stock.Type,Stock.Srl"
                    rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
                ElseIf obgroup.Value = True Then
                    sqlstring = "Select ' 'as code,stock.docdate,isnull((select name from itemmaster where code=stock.code),0) as name ,(case when stock.qty>0 then stock.qty else 0 end) as qtyreceived ,(case when stock.qty>0 then stock.srl else 0 end) as billno,' ' as asscodeno,isnull((select name from master where code=stock.party),' ') as Party, ' ' as range,"
                    sqlstring = sqlstring + " (case when stock.qty<0 then stock.srl else 0 end) as noteno,round((case when stock.qty<0 then abs(stock.qty) else 0 end),3) as qtyissue,' ' as a,0 as b,' '  as c,0 as d,round((SELECT SUM(qty) FROM stock AS a WHERE code = stock.code AND docdate <= stock.docdate ),3) AS [Closing Balance], ' ' as e,' ' as f From Stock Where  Stock.Branch = '" & cmbbranch.Text & "'  And Stock.ExciseAs > 0  And Stock.SubType In('IC','OC','FS' "
                    sqlstring = sqlstring + " ,'PR','RP','CP','IM','CS','US','NP') and stock.Code In (select code from itemmaster where grp = '" & temp1 & "' and tariff<>' ') And "
                    sqlstring = sqlstring + " (stock.DocDate BETWEEN '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And Left(Stock.Authorise,1) = 'A' And Stock.NotInStock=0 Order By Stock.DocDate,Case When Stock.Qty>0 then 0 Else 1"
                    sqlstring = sqlstring + " End,Stock.SubType,Stock.Type,Stock.Srl"
                    rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
                End If
                minv = temp
                If Chkblank.Value = True Then
                    RS2WS rst, Range(temp)
                    rst.Close
                    rsl.MoveNext
                Else
                    If rst.EOF <> True Then
                        RS2WS rst, Range(temp)
                        rst.Close
                        rsl.MoveNext
                    Else
                        rst.Close
                        rsl.MoveNext
                    End If
                End If
            Next
        Loop
        rsl.Close
        ActiveSheet.PageSetup.PaperSize = xlPaperA4
        ActiveSheet.PageSetup.Zoom = 70
        rmRegisters.Hide
    End If
''''''''''''''''''''''''''''''''''''''''''''''''''''  If Product Group wise Print is True END '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
        
ElseIf obrg23a2.Value = True Then
    
    temp = "A12"
    'Clear Page Breaks
    ActiveSheet.ResetAllPageBreaks
    rsl.CursorLocation = adUseClient
    rst.CursorLocation = adUseClient
    
    If obcode.Value = True Then
        tcode = cmbcode.Text        '
        rsl.Open "select code from itemmaster where code ='" & tcode & "' order by code", cnt, adOpenDynamic, adLockOptimistic
    '   MsgBox rsl.RecordCount
    ElseIf obgroup.Value = True Then
        tcode = cmbcode.Text
        rsl.Open "select code from itemmaster where name ='" & tcode & "' order by code", cnt, adOpenDynamic, adLockOptimistic
    ElseIf obname.Value = True Then
        sqlstr = "select code from itemmaster where name='" & cmbcode.Text & "'"
        rst.Open sqlstr, cnt, adOpenDynamic, adLockOptimistic
        'MsgBox rst.RecordCount
        tcode = rst!code
        rst.Close
        sqlstr = "select code from itemmaster where grp = '" & tcode & "' and tariff <>' ' order by code "
        rsl.Open sqlstr, cnt, adOpenDynamic, adLockOptimistic
       'MsgBox rsl.RecordCount
    End If
    
    line = 1
    Do While Not rsl.EOF
       
        For R = 0 To rsl.RecordCount - 1
            temp1 = rsl!code
            'ActiveCell.Rows
            ActiveSheet.Cells(line, 1) = ActiveSheet.Rows.Cells(1, 1).Value
            ActiveSheet.Cells(line + 1, 1) = ActiveSheet.Rows.Cells(2, 1).Value
            ActiveSheet.Cells(line + 2, 1) = ActiveSheet.Rows.Cells(3, 1).Value
             
            ActiveSheet.Cells(line + 3, 1) = "Product Code = "
            string1 = "select code+' - '+Name as Data from itemmaster where code ='" & rsl!code & "'"
            
            rs1.Open string1, cnt, adOpenStatic, adLockReadOnly
            ActiveSheet.Cells(line + 3, 2) = CStr(rs1!Data)
            rs1.Close
           
            If obname.Value = True Then
                sqlstring = "Select ' 'as code,stock.docdate,(select name from itemmaster where code=stock.code) name ,(case when stock.qty>0 then stock.qty else 0 end) as qtyreceived ,(case when stock.qty>0 then stock.srl else 0 end) as billno,' ' as asscodeno,(select name from master where code=stock.party) as Party, ' ' as range,"
                sqlstring = sqlstring + " (case when stock.qty<0 then stock.srl else 0 end) as noteno,round((case when stock.qty<0 then abs(stock.qty) else 0 end),3) as qtyissue,' ' as a,0 as b,' '  as c,0 as d,round((SELECT SUM(qty) FROM stock AS a WHERE code = stock.code AND docdate <= stock.docdate ),3) AS [Closing Balance], ' ' as e,' ' as f From Stock Where  Stock.Branch = '" & cmbbranch.Text & "'  And Stock.ExciseAs > 0  And Stock.SubType In('IC','OC','FS' "
                sqlstring = sqlstring + " ,'IS','MB','MP','PR','RP','CP','IM','CS','US','XS','RS','GT','NS','NP') and stock.Code In ('" & temp1 & "') And "
                sqlstring = sqlstring + " (stock.DocDate BETWEEN '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And Left(Stock.Authorise,1) = 'A' And Stock.NotInStock=0 Order By Stock.DocDate,Case When Stock.Qty>0 then 0 Else 1"
                sqlstring = sqlstring + " End,Stock.SubType,Stock.Type,Stock.Srl"
                rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
            ElseIf obgroup.Value = True Then
                sqlstring = "Select ' 'as code,stock.docdate,(select name from itemmaster where code=stock.code) name ,(case when stock.qty>0 then stock.qty else 0 end) as qtyreceived ,(case when stock.qty>0 then stock.srl else 0 end) as billno,' ' as asscodeno,(select name from master where code=stock.party) as Party, ' ' as range,"
                sqlstring = sqlstring + " (case when stock.qty<0 then stock.srl else 0 end) as noteno,round((case when stock.qty<0 then abs(stock.qty) else 0 end),3) as qtyissue,' ' as a,0 as b,' '  as c,0 as d,round((SELECT SUM(qty) FROM stock AS a WHERE code = stock.code AND docdate <= stock.docdate ),3) AS [Closing Balance], ' ' as e,' ' as f From Stock Where  Stock.Branch = '" & cmbbranch.Text & "'  And Stock.ExciseAs > 0  And Stock.SubType In('IC','OC','FS' "
                sqlstring = sqlstring + " ,'PR','RP','CP','IM','CS','US','NP') and stock.Code In (select code from itemmaster where grp = '" & temp1 & "' and tariff<>' ') And "
                sqlstring = sqlstring + " (stock.DocDate BETWEEN '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And Left(Stock.Authorise,1) = 'A' And Stock.NotInStock=0 Order By Stock.DocDate,Case When Stock.Qty>0 then 0 Else 1"
                sqlstring = sqlstring + " End,Stock.SubType,Stock.Type,Stock.Srl"
                rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
            End If
                        
            minv = temp
            RS2WS rst, Range(temp)
            
            rst.Close
        rsl.MoveNext
        Next
    Loop
    rsl.Close
    'ActiveSheet.PageSetup.PaperSize = xlPaperA4
    'ActiveSheet.PageSetup.Zoom = 70
    frmRegisters.Hide

                        ''''' RG - 23 - C PART - I '''''

ElseIf obrg23c1.Value = True Then

    If obgroup.Value = True Then
        temp = "A12"
        'Clear Page Breaks
        ActiveSheet.ResetAllPageBreaks
        rsl.CursorLocation = adUseClient
        rst.CursorLocation = adUseClient
        If obcode.Value = True Then
            tcode = cmbcode.Text        '
            rsl.Open "select code from itemmaster where code ='" & tcode & "' order by code", cnt, adOpenDynamic, adLockOptimistic
           'MsgBox rsl.RecordCount
        ElseIf obgroup.Value = True Then
            tcode = cmbcode.Text
            rsl.Open "select code from itemmaster where name ='" & tcode & "' order by code", cnt, adOpenDynamic, adLockOptimistic
        ElseIf obname.Value = True Then
            sqlstr = "select code from itemmaster where name='" & cmbcode.Text & "'"
            rst.Open sqlstr, cnt, adOpenDynamic, adLockOptimistic
           'MsgBox rst.RecordCount
            tcode = rst!code
            rst.Close
        End If
        line = 1
        If obgroup.Value = True Then
            sqlstring = "select ' ' as sr ,stock.docdate,(select name from itemmaster where code=stock.code)  as IName,' ' as idmark,stock.qty as qtyreceived,(select billnumber from purchase where yearcode=stock.yearcode and type=stock.type and srl=stock.srl) as Invno,"
            sqlstring = sqlstring + " isnull((select eccno from excisedetails where code=stock.party),' ') as eccno,(select name from master where code=stock.party) as PName,"
            sqlstring = sqlstring + " isnull((select Range from excisedetails where code=stock.party),' ') as Prange   from stock  inner join ledger on ledger.yearcode=stock.yearcode "
            sqlstring = sqlstring + " and ledger.type=stock.type  and ledger.srl=stock.srl and ledger.code='000009995' where  "
            sqlstring = sqlstring + " exciseas >0  and stock.docdate between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "'  order by stock.docdate"
            rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
        ElseIf obname.Value = True Then
            sqlstring = "Select ' 'as code,stock.docdate,(select name from itemmaster where code=stock.code) name ,(case when stock.qty>0 then stock.qty else 0 end) as qtyreceived ,(case when stock.qty>0 then stock.srl else 0 end) as billno,' ' as asscodeno,(select name from master where code=stock.party) as Party, ' ' as range,"
            sqlstring = sqlstring + " (case when stock.qty<0 then stock.srl else 0 end) as noteno,round((case when stock.qty<0 then abs(stock.qty) else 0 end),3) as qtyissue,' ' as a,0 as b,' '  as c,0 as d,round((SELECT SUM(qty) FROM stock AS a WHERE code = stock.code AND docdate <= stock.docdate ),3) AS [Closing Balance], ' ' as e,' ' as f From Stock Where  Stock.Branch = '" & cmbbranch.Text & "'  And Stock.ExciseAs > 0  And Stock.SubType In('IC','OC','FS' "
            sqlstring = sqlstring + " ,'PR','RP','CP','IM','CS','US','NP') and stock.Code In (select code from itemmaster where grp = '" & tcode & "' ) And "
            sqlstring = sqlstring + " (stock.DocDate BETWEEN '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And Left(Stock.Authorise,1) = 'A' And Stock.NotInStock=0 Order By Stock.DocDate,Case When Stock.Qty>0 then 0 Else 1"
            sqlstring = sqlstring + " End,Stock.SubType,Stock.Type,Stock.Srl"
            rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
        End If
        minv = temp
        If Chkblank.Value = True Then
            RS2WS rst, Range(temp)
            rst.Close
            rsl.MoveNext
        Else
            If rst.EOF <> True Then
                RS2WS rst, Range(temp)
                rst.Close
                rsl.MoveNext
            Else
                rst.Close
                rsl.MoveNext
            End If
        End If
        rsl.Close
        ActiveSheet.Columns.Font.Size = 8
        ActiveSheet.PageSetup.Orientation = xlLandscape
        ActiveSheet.PageSetup.PaperSize = xlPaperA4
        ActiveSheet.PageSetup.Zoom = 90
        frmRegisters.Hide
''''''''''''''''''''''''''''''''''''''''''''''''''''  If Product Group wise Print is True '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    
    ElseIf obname.Value = True Or obcode.Value = True Then
        temp = "A12"
       'Clear Page Breaks
        ActiveSheet.ResetAllPageBreaks
        rsl.CursorLocation = adUseClient
        rst.CursorLocation = adUseClient
        If obcode.Value = True Then
            tcode = cmbcode.Text        '
            rsl.Open "select code from itemmaster where code ='" & tcode & "' order by code", cnt, adOpenDynamic, adLockOptimistic
           'msgBox rsl.RecordCount
        ElseIf obgroup.Value = True Then
            tcode = cmbcode.Text
            rsl.Open "select code from itemmaster where name ='" & tcode & "' order by code", cnt, adOpenDynamic, adLockOptimistic
        ElseIf obname.Value = True Then
            sqlstr = "select code from itemmaster where name='" & cmbcode.Text & "'"
            rst.Open sqlstr, cnt, adOpenDynamic, adLockOptimistic
           'MsgBox rst.RecordCount
            tcode = rst!code
            rst.Close
            sqlstr = "select code from itemmaster where grp = '" & tcode & "'  order by code "
            rsl.Open sqlstr, cnt, adOpenDynamic, adLockOptimistic
           'MsgBox rsl.RecordCount
        End If
        line = 1
        Do While Not rsl.EOF
            For R = 0 To rsl.RecordCount - 1
                temp1 = rsl!code
                ActiveSheet.Cells(line + 3, 1) = "Product Code = "
                string1 = "select code+' - '+Name as Data from itemmaster where code ='" & rsl!code & "'"
                rs1.Open string1, cnt, adOpenStatic, adLockReadOnly
                ActiveSheet.Cells(line + 3, 2) = CStr(rs1!Data)
                rs1.Close
                If obname.Value = True Or obcode.Value = True Then
                    sqlstring = "Select ' ' as code,stock.docdate,isnull((select name from itemmaster where code=stock.code),' ') as name ,(case when stock.qty>0 then stock.qty else 0 end) as qtyreceived ,(case when stock.qty>0 then stock.srl else 0 end) as billno,' ' as asscodeno,isnull((select name from master where code=stock.party),' ') as Party, ' ' as range,"
                    sqlstring = sqlstring + " (case when stock.qty<0 then stock.srl else 0 end) as noteno,round((case when stock.qty<0 then abs(stock.qty) else 0 end),3) as qtyissue,' ' as a,0 as b,' '  as c,0 as d,round((SELECT SUM(qty) FROM stock AS a WHERE code = stock.code AND docdate <= stock.docdate ),3) AS [Closing Balance], ' ' as e,' ' as f From Stock Where  Stock.Branch = '" & cmbbranch.Text & "'  And Stock.ExciseAs > 0  And Stock.SubType In('IC','OC','FS' "
                    sqlstring = sqlstring + " ,'IS','MB','MP','PR','RP','CP','IM','CS','US','XS','RS','GT','NS','NP') and stock.Code In ('" & rsl!code & "') And "
                    sqlstring = sqlstring + " (stock.DocDate BETWEEN '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And Left(Stock.Authorise,1) = 'A' And Stock.NotInStock=0 Order By Stock.DocDate,Case When Stock.Qty>0 then 0 Else 1"
                    sqlstring = sqlstring + " End,Stock.SubType,Stock.Type,Stock.Srl"
                    rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
                ElseIf obgroup.Value = True Then
                    sqlstring = "Select ' 'as code,stock.docdate,isnull((select name from itemmaster where code=stock.code),0) as name ,(case when stock.qty>0 then stock.qty else 0 end) as qtyreceived ,(case when stock.qty>0 then stock.srl else 0 end) as billno,' ' as asscodeno,isnull((select name from master where code=stock.party),' ') as Party, ' ' as range,"
                    sqlstring = sqlstring + " (case when stock.qty<0 then stock.srl else 0 end) as noteno,round((case when stock.qty<0 then abs(stock.qty) else 0 end),3) as qtyissue,' ' as a,0 as b,' '  as c,0 as d,round((SELECT SUM(qty) FROM stock AS a WHERE code = stock.code AND docdate <= stock.docdate ),3) AS [Closing Balance], ' ' as e,' ' as f From Stock Where  Stock.Branch = '" & cmbbranch.Text & "'  And Stock.ExciseAs > 0  And Stock.SubType In('IC','OC','FS' "
                    sqlstring = sqlstring + " ,'PR','RP','CP','IM','CS','US','NP') and stock.Code In (select code from itemmaster where grp = '" & temp1 & "' and tariff<>' ') And "
                    sqlstring = sqlstring + " (stock.DocDate BETWEEN '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And Left(Stock.Authorise,1) = 'A' And Stock.NotInStock=0 Order By Stock.DocDate,Case When Stock.Qty>0 then 0 Else 1"
                    sqlstring = sqlstring + " End,Stock.SubType,Stock.Type,Stock.Srl"
                    rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
                End If
                minv = temp
                If Chkblank.Value = True Then
                    RS2WS rst, Range(temp)
                    rst.Close
                    rsl.MoveNext
                Else
                    If rst.EOF <> True Then
                        RS2WS rst, Range(temp)
                        rst.Close
                        rsl.MoveNext
                    Else
                        rst.Close
                        rsl.MoveNext
                    End If
                End If
            Next
        Loop
        rsl.Close
        ActiveSheet.PageSetup.PaperSize = xlPaperA4
        ActiveSheet.PageSetup.Zoom = 70
        frmRegisters.Hide
    End If

'''''''''''''''''''''''''''''''''''''''''''' RG - 23 - C PART - I  END ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''

''''''''''''''''''''''''''''''''''''''''''''   Personel Acount Ledger  ''''''''''''''''''''''''''''''''''''
ElseIf obpla.Value = True Then
    line = 1
    temp = "A9"
    'Clear Page Breaks
    ActiveSheet.Rows.UnMerge
    ActiveSheet.ResetAllPageBreaks
    ActiveSheet.Rows.Clear
    rsl.CursorLocation = adUseClient
    rst.CursorLocation = adUseClient
    sqlstring = "Select '' as Srno,l.docdate as Docdate,l.narr as Narr,l.type+'-'+l.srl as EntryNo,l.docdate as EntryDate,L.code as code,l.debit as Debit,l.credit as Credit From Ledger L Where L.Branch = 'GC0000' And L.Code In('000009999','000100011','000009983') And L.DocDate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' Order By l.docdate,l.type,l.srl,l.sno"
    rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
    'RS2WS rst, Range(temp)
    Call placalc
    rst.Close
    
    ActiveSheet.Columns.Font.Size = 8
    ActiveSheet.PageSetup.Orientation = xlLandscape
    ActiveSheet.PageSetup.PaperSize = xlPaperA4
    ActiveSheet.PageSetup.Zoom = 90
    frmRegisters.Hide
End If
ActiveSheet.Rows.Font.Name = "Century Gothic"
End Sub




Private Sub Image1_Click()

End Sub


Private Sub obcode_Click()

'Call connection
If obRG1.Value = True Then
    Chkblank.Visible = False
    lblgroup.Visible = False
    lbltariff.Visible = False
    lblCode.Visible = True
    lblname.Visible = False
       rst.Open ("select code+' '+name from itemmaster where grp in(select code From itemmaster where grp='000002')and flag<>'G' order by code "), cnt, adOpenDynamic, adLockOptimistic
       cmbcode.Clear
    While rst.EOF <> True
        cmbcode.AddItem rst.Fields(0)
        rst.MoveNext
    Wend
    rst.Close
ElseIf obrg23a1.Value = True Then
    Chkblank.Visible = False
    lblgroup.Visible = False
    lbltariff.Visible = False
    lblCode.Visible = True
    lblname.Visible = False
    rst.Open ("SELECT code FROM ItemMaster WHERE Grp IN (SELECT Code FROM ItemMaster  WHERE  Grp = '000003' ) AND Flag <> 'G' and tariff <>' ' ORDER BY Code"), cnt, adOpenDynamic, adLockOptimistic
    cmbcode.Clear
    While rst.EOF <> True
        cmbcode.AddItem rst.Fields(0)
        rst.MoveNext
    Wend
    rst.Close
End If
End Sub

Private Sub obgroup_Click()
If obrg23a1.Value = True Then
    Chkblank.Visible = True
    lblgroup.Visible = True
    lbltariff.Visible = False
    lblCode.Visible = False
    lblname.Visible = False
    mrs.Open " select name From itemmaster where grp='000003' and flag <>'l'order by name ", cnt, adOpenStatic, adLockReadOnly
     cmbcode.Clear
     While mrs.EOF <> True
        cmbcode.AddItem mrs.Fields(0)
        mrs.MoveNext
     Wend
     mrs.Close
ElseIf obrg23c1.Value = True Then
    Chkblank.Visible = True
    lblgroup.Visible = True
    lbltariff.Visible = False
    lblCode.Visible = False
    lblname.Visible = False
    mrs.Open " select name From itemmaster where flag <>'l'order by name ", cnt, adOpenStatic, adLockReadOnly
     cmbcode.Clear
     While mrs.EOF <> True
        cmbcode.AddItem mrs.Fields(0)
        mrs.MoveNext
     Wend
     mrs.Close
End If
End Sub


Private Sub obname_Click()
    'Call connection
    Chkblank.Visible = True
    If obRG1.Value = True Then
        obgroup.Enabled = False
    End If
    lblgroup.Visible = False
    lbltariff.Visible = False
    lblCode.Visible = False
    lblname.Visible = True
        
    If obRG1.Value = True Then
         
        rst.Open ("select name From itemmaster where grp='000002' order by name"), cnt, adOpenDynamic, adLockOptimistic
            
            cmbcode.Clear
        While rst.EOF <> True
            cmbcode.AddItem rst.Fields(0)
            rst.MoveNext
        Wend
        rst.Close
        rst.Open ("select dft from allocations where name='Quality' order by dft"), cnt, adOpenDynamic, adLockOptimistic
            
            cmbquality.Clear
        While rst.EOF <> True
            cmbquality.AddItem rst.Fields(0)
            rst.MoveNext
        Wend
        rst.Close
        
        rst.Open ("select dft from allocations where name='Colours'order by dft"), cnt, adOpenDynamic, adLockOptimistic
            
            cmbcolour.Clear
        While rst.EOF <> True
            cmbcolour.AddItem rst.Fields(0)
            rst.MoveNext
        Wend
        rst.Close
             
             'Here we add the Recordset to the sheet from A1
            'rnStart.CopyFromRecordset rst
             
             'Cleaning up.
            'rst.Close
            
            Set rst = Nothing
  ElseIf obrg23a1.Value = True Then
    rst.Open ("select name From itemmaster where grp='000003' and flag <>'l'order by name"), cnt, adOpenDynamic, adLockOptimistic
        cmbcode.Clear
        While rst.EOF <> True
            cmbcode.AddItem rst.Fields(0)
            rst.MoveNext
        Wend
        rst.Close
  
  
  ElseIf obrg23c1.Value = True Then
  rst.Open ("select name From itemmaster where  flag <>'l'order by name"), cnt, adOpenDynamic, adLockOptimistic
        cmbcode.Clear
        While rst.EOF <> True
            cmbcode.AddItem rst.Fields(0)
            rst.MoveNext
        Wend
        rst.Close
  End If
  
  
  
End Sub

Private Sub obtariff_Click()
Chkblank.Visible = True
lblgroup.Visible = False
lbltariff.Visible = True
lblCode.Visible = False
lblname.Visible = False
mrs.Open " select distinct tariff from itemmaster ", cnt, adOpenStatic, adLockReadOnly
 cmbcode.Clear
 While mrs.EOF <> True
    cmbcode.AddItem mrs.Fields(0)
    mrs.MoveNext
 Wend
 mrs.Close
End Sub

Private Sub txtdatabase_Change()
para.Rows.Cells(3, 1).Formula = txtdatabase.Text

End Sub

Private Sub txtdatabase_Enter()
Call UserForm_Initialize
End Sub

Private Sub txtntfatSet_Change()
para.Rows.Cells(2, 1).Formula = txtntfatSet.Text
End Sub

Private Sub txtServer_Change()
para.Rows.Cells(1, 1).Formula = txtServer.Text
End Sub

Private Sub UserForm_Initialize()
Dim mconn As New ADODB.connection
  Dim Sname As String
  Dim Database As String
  txtServer.Text = para.Rows.Cells(1, 1)
  txtntfatSet.Text = para.Rows.Cells(2, 1)
  txtdatabase.Text = para.Rows.Cells(3, 1)
  

  
  Set cnt = Nothing
  
  
  cnt.Open ("Provider=SQLOLEDB.1;uid=SA;connectiontimedout=0;Initial Catalog='" & txtdatabase.Text & "';Data Source='" & txtServer.Text & "'")
  
  'where Nature001 is  SQL  Database & DELL-PC is SQL Server
  Set mconn = Nothing
  mconn.Open ("Provider=SQLOLEDB.1;uid=Sa;Initial Catalog='" & txtntfatSet.Text & "';Data Source='" & txtServer.Text & "'")
  mrs.Open " Select name from tfatcomp", mconn, adOpenStatic, adLockReadOnly
  cmbcomp.Clear
  While mrs.EOF <> True
    cmbcomp.AddItem mrs.Fields(0)
  mrs.MoveNext
  Wend
  cmbcomp.Text = para.Rows.Cells(4, 2)
  mrs.Close
  
  mrs.Open " Select code from tfatbranch", mconn, adOpenStatic, adLockReadOnly
  cmbbranch.Clear
  While mrs.EOF <> True
    cmbbranch.AddItem mrs.Fields(0)
    mrs.MoveNext
  Wend
  cmbbranch.Text = para.Rows.Cells(4, 5)

  mrs.Close
  mrs.Open " Select code+'-'+Name from stores", cnt, adOpenStatic, adLockReadOnly
  While mrs.EOF <> True
    cmbstore.AddItem mrs.Fields(0)
    mrs.MoveNext
  Wend
    cmbstore.Text = para.Rows.Cells(5, 2)
  mrs.Close
  
  obRG1.Value = True
  obname.Value = True
  DTPSDate.Value = Now()
  DTPEDate.Value = Now()
 
'Call Add_Results_Of_ADO_Recordset
End Sub


Sub Add_Results_Of_ADO_Recordset()
     'This was set up using Microsoft  ActiveX Data Components version 2.8
     
     'where BI is  SQL  Database & AURDWDEV01 is SQL Server
     
    'rst.Open ("select code From itemmaster where grp='000002' order by code"), cnt, adOpenDynamic, adLockOptimistic
      
    '.cmbcode.Clear
'While rst.EOF <> True
'    UserForm1.cmbcode.AddItem rst.Fields(0)
    
'    rst.MoveNext
'Wend
'rst.Close
rst.Open ("select dft from allocations where name='Quality' order by dft"), cnt, adOpenDynamic, adLockOptimistic
    
    cmbquality.Clear
While rst.EOF <> True
    cmbquality.AddItem rst.Fields(0)
    rst.MoveNext
Wend
rst.Close
rst.Open ("select dft from allocations where name='Colours' order by dft"), cnt, adOpenDynamic, adLockOptimistic
    
    cmbcolour.Clear
While rst.EOF <> True
    cmbcolour.AddItem rst.Fields(0)
    rst.MoveNext
Wend
rst.Close
     'Here we add the Recordset to the sheet from A1
    'rnStart.CopyFromRecordset rst
     
     'Cleaning up.
    'rst.Close
    
    Set rst = Nothing
    

End Sub
Private Sub obRG1_Click()
    Call obenable
    cmbquality.Visible = True
    cmbcolour.Visible = True
    obname.Value = True
    lblquality.Visible = True
    lblcolour.Visible = True
    lblrg23aii.Visible = False
    lblrg23ai.Visible = False
    Lblrg23ci.Visible = False
    Lblrg23cii.Visible = False
    Lblpla.Visible = False
    Lblrt12er1.Visible = False
    Lblrt12sup.Visible = False
    lblrg1.Visible = True
    RG1.Activate
    Call obname_Click
End Sub
Private Sub obrg23a1_Click()
    Call obenable
    cmbquality.Visible = False
    cmbcolour.Visible = False
    obgroup.Enabled = True
    lblgroup.Visible = False
    lblquality.Visible = False
    lblcolour.Visible = False
    lblrg23aii.Visible = False
    lblrg23ai.Visible = True
    Lblrg23ci.Visible = False
    Lblrg23cii.Visible = False
    Lblpla.Visible = False
    Lblrt12er1.Visible = False
    Lblrt12sup.Visible = False
    lblrg1.Visible = False
    RG23AI.Activate
    Call obname_Click
End Sub

Private Sub obrg23a2_Click()
    Call obenable
    lblrg23aii.Visible = True
    lblrg23ai.Visible = False
    Lblrg23ci.Visible = False
    Lblrg23cii.Visible = False
    Lblpla.Visible = False
    Lblrt12er1.Visible = False
    Lblrt12sup.Visible = False
    lblrg1.Visible = False
    RG23AII.Activate
End Sub

Private Sub obrg23c1_Click()
    Call obenable
    cmbquality.Visible = False
    cmbcolour.Visible = False
    obgroup.Enabled = True
    lblquality.Visible = False
    lblcolour.Visible = False
    lblrg23aii.Visible = False
    lblrg23ai.Visible = False
    Lblrg23ci.Visible = True
    Lblrg23cii.Visible = False
    Lblpla.Visible = False
    Lblrt12er1.Visible = False
    Lblrt12sup.Visible = False
    lblrg1.Visible = False
    obgroup.Value = True
    RG23CI.Activate
End Sub

Private Sub obrt12er1_Click()
    lblrg23aii.Visible = False
    lblrg23ai.Visible = False
    Lblrg23ci.Visible = False
    Lblrg23cii.Visible = False
    Lblpla.Visible = False
    Lblrt12er1.Visible = True
    Lblrt12sup.Visible = False
    lblrg1.Visible = False
    RT12.Activate
End Sub
Private Sub obrt12sup_Click()
    lblrg23aii.Visible = False
    lblrg23ai.Visible = False
    Lblrg23ci.Visible = False
    Lblrg23cii.Visible = False
    Lblpla.Visible = False
    Lblrt12er1.Visible = False
    Lblrt12sup.Visible = True
    lblrg1.Visible = False
    RT12S.Activate
End Sub
Private Sub obpla_Click()
    obname.Enabled = False
    obcode.Enabled = False
    obgroup.Enabled = False
    obtariff.Enabled = False
    obname.Value = False
    lblrg23aii.Visible = False
    lblrg23ai.Visible = False
    Lblrg23ci.Visible = False
    Lblrg23cii.Visible = False
    Lblpla.Visible = True
    Lblrt12er1.Visible = False
    Lblrt12sup.Visible = False
    lblrg1.Visible = False
    PLA.Activate
End Sub
Private Sub obrg23c2_Click()
    Call obenable
    lblrg23aii.Visible = False
    lblrg23ai.Visible = False
    Lblrg23ci.Visible = False
    Lblrg23cii.Visible = True
    Lblpla.Visible = False
    Lblrt12er1.Visible = False
    Lblrt12sup.Visible = False
    lblrg1.Visible = False
    RG23CII.Activate
End Sub
Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
If SaveAsUI = False Then
    Cancel = True
    MsgBox "You cannot save this workbook.  Use Save As"
End If
End Sub
Sub obenable()
obcode.Enabled = True
obname.Enabled = True
obgroup.Enabled = True
obtariff.Enabled = True
End Sub
Private Sub cmbbranch_Change()
para.Rows.Cells(4, 5) = cmbbranch.Text

End Sub



Private Sub cmbcomp_change()
    para.Rows.Cells(4, 2) = cmbcomp.Text
End Sub
Private Sub cmbstore_change()
    para.Rows.Cells(5, 2) = cmbstore.Text
End Sub

Sub placalc()
R = 9
   
   ActiveSheet.Rows.Cells(line, 1).Select
   If ActiveSheet.Rows.Cells(line, 1) = ActiveSheet.Rows.Cells(1, 1) Then
   ''' Copy Header '''
        para.Activate
        para.Range("A62:W64").Copy
        PLA.Activate
        ActiveSheet.Cells(line + 5, 1).Select
        ActiveSheet.Paste Destination:=ActiveCell.Cells
   End If
   
   mTypeSrl = rst.Fields(3).Value
   Do While rst.EOF <> True
        PLA.Rows.Cells(R, 1) = rst.Fields(0).Value
        PLA.Rows.Cells(R, 2) = rst.Fields(1).Value
        PLA.Rows.Cells(R, 3) = rst.Fields(2).Value
        PLA.Rows.Cells(R, 4) = rst.Fields(3).Value
        PLA.Rows.Cells(R, 5) = rst.Fields(4).Value
        If rst.Fields(3).Value = mTypeSrl Then
            If rst.Fields(5).Value = "000009999" Then ''' PLA A/c. '''
                PLA.Rows.Cells(R, 9) = rst.Fields(6).Value
                PLA.Rows.Cells(R, 8) = rst.Fields(7).Value
            ElseIf rst.Fields(5).Value = "000100011" Then ''' PLA Cess A/C.'''
                PLA.Rows.Cells(R, 15) = rst.Fields(6).Value
                PLA.Rows.Cells(R, 14) = rst.Fields(7).Value
            ElseIf rst.Fields(5).Value = "000009983" Then ''' Shecess Paid Income A/c.'''
                PLA.Rows.Cells(R, 18) = rst.Fields(6).Value
                PLA.Rows.Cells(R, 17) = rst.Fields(7).Value
            
            
            End If
        rst.MoveNext
        
        End If
        If rst.EOF <> True Then
            If mTypeSrl <> rst.Fields(3).Value Then
                R = R + 1
                mTypeSrl = rst.Fields(3).Value
            End If
        End If
   Loop

End Sub
