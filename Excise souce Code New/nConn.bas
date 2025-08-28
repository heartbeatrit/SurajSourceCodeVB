Attribute VB_Name = "nConn"
Public cnt As New ADODB.Connection, mConn As New ADODB.Connection, IName As String
Public Rst As New ADODB.Recordset, mRs1 As New ADODB.Recordset
Public Rs1 As New ADODB.Recordset, Rsl As New ADODB.Recordset ''' Used for Data Fetch '''
Public mRs As New ADODB.Recordset  ''' Used for Filling Combobox '''
Public mAccessConn As New ADODB.Connection
Public mAccessRs As New ADODB.Recordset
Public mIns As New ADODB.Recordset
Public temp As String, rowno As String, temp1 As String
Public page As String, minv As String, tcode As String
Public incc As Integer, mCount As Integer
Public mline As Integer
Public oExcel As Excel.Application
Public oBook As Workbook
Public oSheet  As Worksheet
Public mAllocations(0 To 50) As String, mACount As Integer
Public Allo1 As String, Allo2 As String, Allo3 As String, Allo4 As String, Allo5 As String, Allo6 As String, Allo7 As String, Allo8 As String, Allo9 As String, Allo10 As String
Public mTemp10 As Integer, mTemp1 As Integer, mTemp2 As Integer, mTemp3 As Integer, mTemp4 As Integer, mTemp5 As Integer, mTemp6 As Integer, mTemp7 As Integer, mTemp8 As Integer, mTemp9 As Integer
Public xTempQuery As String, xGroupQuery As String
Sub Rg1Header()
        oSheet.range("A1:Y1").Select
        Selection.Merge
        oSheet.Rows.Cells(1, 1).Formula = "FORM R. G. 1 DAILY STOCK ACCOUNT"
        oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
        oSheet.Rows.Cells(1, 1).Font.Bold = True
        oSheet.range("A2:Y2").Select
        Selection.Merge
        
        Dim mFdate As String, mTDate As String
        mFdate = Format(frmExcise.DTPSDate.Value, "dd-MMM-yyyy")
        mTDate = Format(frmExcise.DTPEDate.Value, "dd-MMM-yyyy")
        
        oSheet.Rows.Cells(2, 1).Formula = "(Under Rule 10)"
        oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter
        oSheet.Rows.Cells(2, 1).Font.Bold = True
        
        oSheet.range("A3:Y3").Select
        oSheet.Rows.Cells(3, 1).Formula = "To be maintainned under rule 10 of Central Excise Rules 2002"
        oSheet.Rows.Cells(3, 1).HorizontalAlignment = xlCenter
        
        Dim mParty As String, mPin As String, mBranch As String, mAdrl1 As String, mAdrl2 As String, mAdrl3 As String, mCIty As String, mEccno As String, mRange As String, mDiv As String
        
        mParty = FindValuenTfatSet("Select Name From " + mnTfatSet + ".Dbo.TfatComp  Where Name = '" + frmExcise.CmbComp + "' ")
        mBranch = FindValuenTfatSet("Select Name From " + mnTfatSet + ".Dbo.TfatBranch Where Code+'-'+Name = '" + frmExcise.CmbBranch + "' ")
        mAdrl1 = FindValuenTfatSet("Select Addrl1 From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl2 = FindValuenTfatSet("Select Addrl2 From " + mnTfatSet + ".Dbo.Tfatbranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl3 = FindValuenTfatSet("Select Addrl3 From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mCIty = FindValuenTfatSet("Select aCity From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mPin = FindValuenTfatSet("Select aPin From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mEccno = FindValuenTfatSet("Select ECCno From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mRange = FindValuenTfatSet("Select Range   From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mDiv = FindValuenTfatSet("Select  Div  From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        
        oSheet.Rows.Cells(4, 1).Formula = mParty + " (" + mBranch + ")"
        oSheet.Rows.Cells(5, 1).Formula = mAdrl1
        oSheet.Rows.Cells(6, 1).Formula = mAdrl2 + ", " + mAdrl2
        oSheet.Rows.Cells(7, 1).Formula = FindValuenTfatSet("select Name from tfatcity where code='" + mCIty + "'") + "-" + mPin
        oSheet.Rows.Cells(8, 1).Formula = "ECC No. : " + mEccno
        oSheet.Rows.Cells(9, 1).Formula = "Range : " + mRange + "   " + "Div : " + mDiv
        
        oSheet.Rows.Cells(4, 1).Font.Bold = True
        oSheet.Rows.Cells(5, 1).Font.Bold = True
        oSheet.Rows.Cells(6, 1).Font.Bold = True
        oSheet.Rows.Cells(7, 1).Font.Bold = True
        oSheet.Rows.Cells(8, 1).Font.Bold = True
        oSheet.Rows.Cells(9, 1).Font.Bold = True
        
        oSheet.Rows.Cells(10, 1).Formula = "From Date : " + mFdate + "  " + "To Date : " + mTDate
        If frmExcise.OBTariff.Value = True Then
            oSheet.Rows.Cells(11, 1).Formula = "Tariff : " + frmExcise.CmbCode.Text
        End If
        Dim mTariff As String
        
        mTariff = FindValue("Select Chapterhead From Tariffmaster Where Tariff ='" + frmExcise.CmbCode.Text + "'")
        oSheet.Rows.Cells(13, 1).Formula = "Description Of Goods : " + mTariff + ""
        Selection.Merge
        'oSheet.Rows.Cells(15, 1).Formula = "Date"
        'oSheet.Range("B6:E7").Select
        'Selection.Merge
        'oSheet.Rows.Cells(6, 2).Formula = "Quantity"
        'oSheet.Rows.Cells(8, 2).Select
        'ActiveCell.RowHeight = 45
        oSheet.range("B17:C17").Select
        Selection.Merge
        oSheet.Rows.Cells(17, 2).Formula = "Opening Balance"
        oSheet.range("D17:E17").Select
        Selection.Merge
        oSheet.Rows.Cells(17, 4).Formula = "Manufactured"
        oSheet.Rows.Cells(18, 1).Formula = "Date"
        oSheet.Rows.Cells(18, 2).Formula = "Quantity(Kgs)"
        oSheet.Rows.Cells(18, 3).Formula = "Quantity(Nos)"
        oSheet.Rows.Cells(18, 4).Formula = "Quantity(Kgs)" 'Packed
        oSheet.Rows.Cells(18, 5).Formula = "Quantity(Nos)" 'Loose
        oSheet.range("F17:G17").Select
        Selection.Merge
        oSheet.Rows.Cells(17, 6).Formula = "Total Cols (2+3)"
        oSheet.Rows.Cells(18, 6).Formula = "Quantity(Kgs)" 'Packed
        oSheet.Rows.Cells(18, 7).Formula = "Quantity(Nos)" 'Loose
        oSheet.range("H15:U15").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 8).Formula = "Removal Factory"
        oSheet.range("H16:J16").Select
        Selection.Merge
        oSheet.Rows.Cells(16, 8).Formula = "Amount Of Duty Payable"
        oSheet.range("K16:O16").Select
        Selection.Merge
        oSheet.Rows.Cells(16, 11).Formula = "Without Payment Of Duty"
        oSheet.range("R16:U16").Select
        Selection.Merge
        oSheet.Rows.Cells(16, 18).Formula = "Duty Payable"
        oSheet.range("V16:W16").Select
        Selection.Merge
        oSheet.Rows.Cells(16, 22).Formula = "Closing Balance"
        oSheet.range("H17:J17").Select
        Selection.Merge
        oSheet.Rows.Cells(17, 8).Formula = "For Home Consumption"
        oSheet.range("K17:M17").Select
        Selection.Merge
        oSheet.Rows.Cells(17, 11).Formula = "For Export Under Claim For Rebate"
        oSheet.Rows.Cells(18, 8).Formula = "Quantity(Kgs)"
        oSheet.Rows.Cells(18, 9).Formula = "Quantity(Nos)"
        oSheet.Rows.Cells(18, 10).Formula = "Value"
        oSheet.Rows.Cells(18, 11).Formula = "Quantity(Kgs)"
        oSheet.Rows.Cells(18, 12).Formula = "Qantity(Nos)"
        oSheet.Rows.Cells(18, 13).Formula = "Value"
        oSheet.Rows.Cells(18, 14).Formula = "Quantity"
        oSheet.Rows.Cells(18, 15).Formula = "Value"
        
        oSheet.range("L17:L17").Select
        Selection.Merge
        oSheet.Rows.Cells(17, 14).Formula = "For Export Under Bond"
        oSheet.Rows.Cells(17, 15).Formula = "To Other Factories Warehouse Under Bond"
        
        oSheet.range("P17:Q17").Select
        Selection.Merge
        oSheet.Rows.Cells(17, 16).Formula = "For Other Purposes"
        oSheet.Rows.Cells(18, 16).Formula = "Quantity"
        oSheet.Rows.Cells(18, 17).Formula = "Value"
        
        oSheet.range("R17:R18").Select
        Selection.Merge
        oSheet.Rows.Cells(17, 18).Formula = "Rate"
        oSheet.range("S17:S18").Select
        Selection.Merge
        oSheet.Rows.Cells(17, 19).Formula = "Basic Amount"
        
        oSheet.range("T17:T18").Select
        Selection.Merge
        oSheet.Rows.Cells(17, 20).Formula = "EDU. Cess"
        oSheet.range("U17:U18").Select
        Selection.Merge
        oSheet.Rows.Cells(17, 21).Formula = "S.H. Edu Cess"
        
        oSheet.range("V17:W18").Select
        Selection.Merge
        oSheet.Rows.Cells(17, 22).Formula = "In Finish Room"
        oSheet.Rows.Cells(18, 22).Formula = "Kgs"
        'oSheet.Rows.Cells(17, 21).Formula = "In Bounded Store Room(s)"
        oSheet.Rows.Cells(18, 23).Formula = "Nos"
        oSheet.range("X15:Y17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 24).Formula = "Invoice No."
        oSheet.Rows.Cells(18, 24).Formula = "Home"
        oSheet.Rows.Cells(18, 25).Formula = "Export"
        oSheet.range("Z15:Z18").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 26).Formula = "Remarks"
        oSheet.Rows.Cells(15, 26).Orientation = 90
        oSheet.range("AA15:AA18").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 27).Formula = "Signature Of The Assessee Or His Agent"
        oSheet.Rows.Cells(19, 1).Formula = "1"
        oSheet.range("B19:C19").Select
        Selection.Merge
        oSheet.Rows.Cells(19, 2).Formula = "2"
        oSheet.range("D19:E19").Select
        Selection.Merge
        oSheet.Rows.Cells(19, 4).Formula = "3"
        oSheet.range("F19:G19").Select
        Selection.Merge
        oSheet.Rows.Cells(19, 6).Formula = "4"
        oSheet.Rows.Cells(19, 7).Formula = "5"
        oSheet.Rows.Cells(19, 8).Formula = "6"
        oSheet.Rows.Cells(19, 9).Formula = "6"
        oSheet.Rows.Cells(19, 10).Formula = "7"
        oSheet.Rows.Cells(19, 11).Formula = "8"
        oSheet.Rows.Cells(19, 12).Formula = "8"
        oSheet.Rows.Cells(19, 13).Formula = "9"
        oSheet.Rows.Cells(19, 14).Formula = "10"
        oSheet.Rows.Cells(19, 15).Formula = "11"
        oSheet.Rows.Cells(19, 16).Formula = "12"
        oSheet.Rows.Cells(19, 17).Formula = "13"
        oSheet.Rows.Cells(19, 18).Formula = "14"
        oSheet.Rows.Cells(19, 19).Formula = "15"
        oSheet.Rows.Cells(19, 20).Formula = "15(a)"
        oSheet.Rows.Cells(19, 21).Formula = "16"
        oSheet.Rows.Cells(19, 22).Formula = "17"
        oSheet.Rows.Cells(19, 23).Formula = "17"
        oSheet.Rows.Cells(19, 24).Formula = "18"
        oSheet.Rows.Cells(19, 25).Formula = "19"
        oSheet.Rows.Cells(19, 26).Formula = "20"
        oSheet.Rows.Cells(19, 27).Formula = "21"
        
        oSheet.range("A10:AA19").Font.Bold = True
        
        oSheet.range("A15:AA19").WrapText = True
        oSheet.range("A15:AA19").HorizontalAlignment = xlCenter
        oSheet.range("A15:AA19").VerticalAlignment = xlCenter
        oSheet.range("A15:AA19").Borders(xlOutline).LineStyle = xlContinuous
        oSheet.range("A15:AA19").Borders(xlBottom).LineStyle = xlContinuous
        oSheet.range("A15:AA19").Borders(xlRight).LineStyle = xlContinuous
        oSheet.range("A15:AA19").Borders(xlTop).LineStyle = xlContinuous
        oSheet.Rows.Cells(10, 1).HorizontalAlignment = xlLeft
        oSheet.Rows.Cells(11, 1).HorizontalAlignment = xlLeft
        oSheet.Rows.Cells(13, 1).HorizontalAlignment = xlLeft
End Sub

Sub RG32AIIHeader()
        oSheet.range("A1:AD1").Select
        Selection.Merge
        oSheet.Rows.Cells(1, 1).Formula = "FORM R.G.23 A PART - II"
        oSheet.Rows.Cells(1, 1).Font.Bold = True
        oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
        oSheet.range("A2:AD2").Select
        Selection.Merge
        oSheet.Rows.Cells(2, 1).Formula = "Entrybook of Duty Credit on Inputs/Capital goods CENVAT Credit Register"
        oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter
        
        Dim mParty As String, mAdrl1 As String, mAdrl2 As String, mAdrl3 As String, mCIty As String, mEccno As String, mRange As String, mDiv As String
        
        mParty = FindValuenTfatSet("Select Name From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl1 = FindValuenTfatSet("Select Addrl1 From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl2 = FindValuenTfatSet("Select Addrl2 From " + mnTfatSet + ".Dbo.Tfatbranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl3 = FindValuenTfatSet("Select Addrl3 From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mCIty = FindValuenTfatSet("Select aCity +'-'+ aPin From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mEccno = FindValuenTfatSet("Select ECCno From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mRange = FindValuenTfatSet("Select Range   From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mDiv = FindValuenTfatSet("Select  Div  From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        
        oSheet.Rows.Cells(3, 1).Formula = mParty
        'oSheet.Rows.Cells(3, 1).Formula = "Knack Packaging"
        oSheet.Rows.Cells(4, 1).Formula = mAdrl1
        oSheet.Rows.Cells(5, 1).Formula = mAdrl2
        oSheet.Rows.Cells(6, 1).Formula = mAdrl3
        oSheet.Rows.Cells(7, 1).Formula = mCIty
        oSheet.Rows.Cells(8, 1).Formula = "ECC No. : " + mEccno
        oSheet.Rows.Cells(9, 1).Formula = "Range : " + mRange + "   " + "Div : " + mDiv
        
        Dim mFdate As String, mTDate As String
        
        mFdate = Format(frmExcise.DTPSDate.Value, "dd-MMM-yyyy")
        mTDate = Format(frmExcise.DTPEDate.Value, "dd-MMM-yyyy")
        oSheet.Rows.Cells(10, 1).Formula = "From Date : " + mFdate + "  " + "To Date : " + mTDate
        
        
        
        oSheet.Rows.Cells(12, 1).Formula = "Description Of Goods"
        oSheet.range("A13:A17").Select
        Selection.Merge
        oSheet.Rows.Cells(13, 1).Formula = "Sr.No"
        oSheet.range("B13:B17").Select
        Selection.Merge
        oSheet.Rows.Cells(13, 2).Formula = "Date"
        'oSheet.Rows.Cells(8, 2).Select
        'ActiveCell.RowHeight = 45
        oSheet.range("C13:F14").Select
        Selection.Merge
        oSheet.Rows.Cells(13, 3).Formula = "Opening Balance Of Duty Credit"
        oSheet.range("C15:C17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 3).Formula = "Basic Excise duty"
        oSheet.range("D15:D17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 4).Formula = "Additional Duty"
        oSheet.range("E15:E17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 5).Formula = "Ed.Cess"
        oSheet.range("F15:F17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 6).Formula = "Sec. & Higher Ed.Cess"
        
        oSheet.range("G13:H14").Select
        Selection.Merge
        oSheet.range("G15:G17").Select
        Selection.Merge
        
        oSheet.Rows.Cells(15, 7).Formula = "Name Of Supplier"
        oSheet.range("H15:H17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 8).Formula = "Type Of Supplier"
        
        oSheet.range("I13:L14").Select
        Selection.Merge
        oSheet.Rows.Cells(13, 9).Formula = "Fresh Credit Allowed(4 To 6)"
        
        oSheet.range("I15:I17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 9).Formula = "A.R.1/Invoice Other Approved"
        oSheet.range("J15:J17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 10).Formula = "E.C.Code of Supplier"
        oSheet.range("K15:K17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 11).Formula = "Range/Division/customer House From Where Received"
        oSheet.range("L15:L17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 12).Formula = "Folio and Entry No. in Additional"
        oSheet.range("M13:N14").Select
        Selection.Merge
        oSheet.range("M15:M17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 13).Formula = "Ass. Value"
        oSheet.range("N15:N17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 14).Formula = "Rate of Duty"
        
        oSheet.range("O13:R14").Select
        Selection.Merge
        oSheet.Rows.Cells(13, 15).Formula = "Fresh Credited Allowed Amount Of Duty Credited"
        oSheet.range("O15:O17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 15).Formula = "Basic Excise an Additional Duty Of Customs Equivalent to Basic Excise Duty "
        oSheet.range("P15:P17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 16).Formula = "Additional Duty"
        oSheet.range("Q15:Q17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 17).Formula = "Ed.Cess"
        oSheet.range("R15:R17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 18).Formula = "Sec. & Higher Ed.Cess"
        oSheet.range("M13:O13").Select
        Selection.Merge
        oSheet.range("S13:Y14").Select
        Selection.Merge
        oSheet.Rows.Cells(13, 19).Formula = "Debit (9 To 11)"
        oSheet.range("S15:S17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 19).Formula = "A.R.1/Invoice  Other approved document No. & Date"
        oSheet.range("T15:T17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 20).Formula = "CET Sub Heading "
        oSheet.range("U15:U17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 21).Formula = "EC Code Of Buyer"
        oSheet.range("V15:V17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 22).Formula = "Basic Excise Duty or Ed. Cess"
        oSheet.range("W15:W17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 23).Formula = "Other Duties (Specify) 4% Addl. Duty"
        oSheet.range("X15:X17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 24).Formula = "Ed.Cess"
        oSheet.range("Y15:Y17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 25).Formula = "Sec. & Higher Ed. Cess "
        oSheet.range("Z13:AC14").Select
        Selection.Merge
        oSheet.Rows.Cells(13, 26).Formula = "Balance Credit"
        oSheet.range("Z15:Z17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 26).Formula = "Basic Excise Duty an Additional Duty of Customs Equivalent to Basic Excise Duty "
        oSheet.range("AA15:AA17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 27).Formula = "Other Duties (Specify) 4% Addl. Duty"
        oSheet.range("AB15:AB17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 28).Formula = "Ed.Cess "
        oSheet.range("AC15:AC17").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 29).Formula = "Sec. & Higher Ed. Cess "
        
        oSheet.range("AD13:AD17").Select
        Selection.Merge
        
        oSheet.Rows.Cells(13, 30).Formula = "C.Ex Officer's Initials"
        'oSheet.Rows.Cells(5, 25).Orientation = 90
        oSheet.Rows.Cells(18, 1).Formula = "1"
        oSheet.Rows.Cells(18, 2).Formula = "2"
        oSheet.Rows.Cells(18, 3).Formula = "3(a)"
        oSheet.Rows.Cells(18, 4).Formula = "3(b)"
        oSheet.Rows.Cells(18, 5).Formula = "3(c)"
        oSheet.Rows.Cells(18, 6).Formula = "3(d)"
        
        oSheet.Rows.Cells(18, 7).Formula = "4(a)"
        oSheet.Rows.Cells(18, 8).Formula = "4(b)"
        oSheet.Rows.Cells(18, 9).Formula = "5"
        oSheet.Rows.Cells(18, 10).Formula = "5(a)"
        oSheet.Rows.Cells(18, 11).Formula = "5(b)"
        oSheet.Rows.Cells(18, 12).Formula = "5(c)"
        oSheet.Rows.Cells(18, 13).Formula = "6"
        oSheet.Rows.Cells(18, 14).Formula = "7"
        oSheet.Rows.Cells(18, 15).Formula = "8(a)"
        oSheet.Rows.Cells(18, 16).Formula = "8(b)"
        oSheet.Rows.Cells(18, 17).Formula = "8(c)"
        oSheet.Rows.Cells(18, 18).Formula = "8(d)"
    
        oSheet.Rows.Cells(18, 19).Formula = "9(a)"
        oSheet.Rows.Cells(18, 20).Formula = "9(b)"
        oSheet.Rows.Cells(18, 21).Formula = "9(c)"
        oSheet.Rows.Cells(18, 22).Formula = "10"
        oSheet.Rows.Cells(18, 23).Formula = "11"
        oSheet.Rows.Cells(18, 24).Formula = "11(a)"
        oSheet.Rows.Cells(18, 25).Formula = "11(b)"
        oSheet.Rows.Cells(18, 26).Formula = "12(a)"
        oSheet.Rows.Cells(18, 27).Formula = "12(b)"
        oSheet.Rows.Cells(18, 28).Formula = "12(c)"
        oSheet.Rows.Cells(18, 29).Formula = "12(d)"
        oSheet.Rows.Cells(18, 30).Formula = "13"
        oSheet.range("A9:AD18").Font.Bold = True
        oSheet.range("A13:AD18").WrapText = True
        oSheet.range("A9:AD18").HorizontalAlignment = xlCenter
        oSheet.range("A9:AD18").VerticalAlignment = xlCenter
        oSheet.range("A13:AD18").Borders(xlOutline).LineStyle = xlContinuous
        oSheet.range("A13:AD18").Borders(xlBottom).LineStyle = xlContinuous
        oSheet.range("A13:AD18").Borders(xlRight).LineStyle = xlContinuous
        oSheet.range("A13:AD18").Borders(xlTop).LineStyle = xlContinuous
        oSheet.range("A3:A12").HorizontalAlignment = xlLeft
End Sub
Sub RG32CIIHeader()
        oSheet.range("A1:AD1").Select
        Selection.Merge
        oSheet.Rows.Cells(1, 1).Formula = "R.G.23 C PART - II"
        oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
        oSheet.range("A2:AD2").Select
        Selection.Merge
        oSheet.Rows.Cells(2, 1).Formula = "Entrybook of Duty Credit on Inputs/Capital goods CENVAT Credit Register"
        oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter
        
        Dim mParty As String, mAdrl1 As String, mAdrl2 As String, mAdrl3 As String, mCIty As String, mEccno As String, mRange As String, mDiv As String
        
        mParty = FindValuenTfatSet("Select Name From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl1 = FindValuenTfatSet("Select Addrl1 From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl2 = FindValuenTfatSet("Select Addrl2 From " + mnTfatSet + ".Dbo.Tfatbranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl3 = FindValuenTfatSet("Select Addrl3 From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mCIty = FindValuenTfatSet("Select aCity +'-'+ aPin From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mEccno = FindValuenTfatSet("Select ECCno From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mRange = FindValuenTfatSet("Select Range   From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mDiv = FindValuenTfatSet("Select  Div  From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        
        oSheet.Rows.Cells(3, 1).Formula = mParty
        'oSheet.Rows.Cells(3, 1).Formula = "Knack Packaging"
        oSheet.Rows.Cells(4, 1).Formula = mAdrl1
        oSheet.Rows.Cells(5, 1).Formula = mAdrl2
        oSheet.Rows.Cells(6, 1).Formula = mAdrl3
        oSheet.Rows.Cells(7, 1).Formula = mCIty
        oSheet.Rows.Cells(8, 1).Formula = "ECC No. : " + mEccno
        oSheet.Rows.Cells(9, 1).Formula = "Range : " + mRange + "   " + "Div : " + mDiv
        
        Dim mFdate As String, mTDate As String
        
        mFdate = Format(frmExcise.DTPSDate.Value, "dd-MMM-yyyy")
        mTDate = Format(frmExcise.DTPEDate.Value, "dd-MMM-yyyy")
        oSheet.Rows.Cells(10, 1).Formula = "From Date : " + mFdate + "  " + "To Date : " + mTDate
        
        oSheet.Rows.Cells(11, 1).Formula = "Description Of Goods"
        oSheet.range("A12:A16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 1).Formula = "Sr.No"
        oSheet.range("B12:B16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 2).Formula = "Date"
        'oSheet.Rows.Cells(8, 2).Select
        'ActiveCell.RowHeight = 45
        oSheet.range("C12:F13").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 3).Formula = "Opening Balance Of Duty Credit"
        oSheet.range("C14:C16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 3).Formula = "Basic Excise duty"
        oSheet.range("D14:D16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 4).Formula = "Additional Duty"
        oSheet.range("E14:E16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 5).Formula = "Ed.Cess"
        oSheet.range("F14:F16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 6).Formula = "Sec. & Higher Ed.Cess"
        
        oSheet.range("G12:H13").Select
        Selection.Merge
        oSheet.range("G14:G16").Select
        Selection.Merge
        
        oSheet.Rows.Cells(14, 7).Formula = "Name Of Supplier"
        oSheet.range("H14:H16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 8).Formula = "Type Of Supplier"
        
        oSheet.range("I12:L13").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 9).Formula = "Fresh Credit Allowed(4 To 6)"
        
        oSheet.range("I14:I16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 9).Formula = "A.R.1/Invoice Other Approved"
        oSheet.range("J14:J16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 10).Formula = "E.C.Code of Supplier"
        oSheet.range("K14:K16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 11).Formula = "Range/Division/customer House From Where Received"
        oSheet.range("L14:L16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 12).Formula = "Folio and Entry No. in Additional"
        oSheet.range("M12:N13").Select
        Selection.Merge
        oSheet.range("M14:M16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 13).Formula = "Ass. Value"
        oSheet.range("N14:N16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 14).Formula = "Rate of Duty"
        oSheet.range("O12:R13").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 15).Formula = "Fresh Credited Allowed Amount Of Duty Credited"
        oSheet.range("O14:O16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 15).Formula = "Basic Excise an Additional Duty Of Customs Equivalent to Basic Excise Duty "
        oSheet.range("P14:P16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 16).Formula = "Additional Duty"
        oSheet.range("Q14:Q16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 17).Formula = "Ed.Cess"
        oSheet.range("R14:R16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 18).Formula = "Sec. & Higher Ed.Cess"
        oSheet.range("M12:O12").Select
        Selection.Merge
        oSheet.range("S12:Y13").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 19).Formula = "Debit (9 To 11)"
        oSheet.range("S14:S16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 19).Formula = "A.R.1/Invoice  Other approved document No. & Date"
        oSheet.range("T14:T16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 20).Formula = "CET Sub Heading "
        oSheet.range("U14:U16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 21).Formula = "EC Code Of Buyer"
        oSheet.range("V14:V16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 22).Formula = "Basic Excise Duty or Ed. Cess"
        oSheet.range("W14:W16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 23).Formula = "Other Duties (Specify) 4% Addl. Duty"
        oSheet.range("X14:X16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 24).Formula = "Ed.Cess"
        oSheet.range("Y14:Y16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 25).Formula = "Sec. & Higher Ed. Cess "
        oSheet.range("Z12:AC13").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 26).Formula = "Balance Credit"
        oSheet.range("Z14:Z16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 26).Formula = "Basic Excise Duty an Additional Duty of Customs Equivalent to Basic Excise Duty "
        oSheet.range("AA14:AA16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 27).Formula = "Other Duties (Specify) 4% Addl. Duty"
        oSheet.range("AB14:AB16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 28).Formula = "Ed.Cess "
        oSheet.range("AC14:AC16").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 29).Formula = "Sec. & Higher Ed. Cess "
        
        oSheet.range("AD12:AD16").Select
        Selection.Merge
        
        oSheet.Rows.Cells(12, 30).Formula = "C.Ex Officer's Initials"
        'oSheet.Rows.Cells(5, 25).Orientation = 90
        oSheet.Rows.Cells(17, 1).Formula = "1"
        oSheet.Rows.Cells(17, 2).Formula = "2"
        oSheet.Rows.Cells(17, 3).Formula = "3(a)"
        oSheet.Rows.Cells(17, 4).Formula = "3(b)"
        oSheet.Rows.Cells(17, 5).Formula = "3(c)"
        oSheet.Rows.Cells(17, 6).Formula = "3(d)"
        
        oSheet.Rows.Cells(17, 7).Formula = "4(a)"
        oSheet.Rows.Cells(17, 8).Formula = "4(b)"
        oSheet.Rows.Cells(17, 9).Formula = "5"
        oSheet.Rows.Cells(17, 10).Formula = "5(a)"
        oSheet.Rows.Cells(17, 11).Formula = "5(b)"
        oSheet.Rows.Cells(17, 12).Formula = "5(c)"
        oSheet.Rows.Cells(17, 13).Formula = "6"
        oSheet.Rows.Cells(17, 14).Formula = "7"
        oSheet.Rows.Cells(17, 15).Formula = "8(a)"
        oSheet.Rows.Cells(17, 16).Formula = "8(b)"
        oSheet.Rows.Cells(17, 17).Formula = "8(c)"
        oSheet.Rows.Cells(17, 18).Formula = "8(d)"
        
        oSheet.Rows.Cells(17, 19).Formula = "9(a)"
        oSheet.Rows.Cells(17, 20).Formula = "9(b)"
        oSheet.Rows.Cells(17, 21).Formula = "9(c)"
        oSheet.Rows.Cells(17, 22).Formula = "10"
        oSheet.Rows.Cells(17, 23).Formula = "11"
        oSheet.Rows.Cells(17, 24).Formula = "11(a)"
        oSheet.Rows.Cells(17, 25).Formula = "11(b)"
        oSheet.Rows.Cells(17, 26).Formula = "12(a)"
        oSheet.Rows.Cells(17, 27).Formula = "12(b)"
        oSheet.Rows.Cells(17, 28).Formula = "12(c)"
        oSheet.Rows.Cells(17, 29).Formula = "12(d)"
        oSheet.Rows.Cells(17, 30).Formula = "13"
        oSheet.range("A1:AD17").Font.Bold = True
        oSheet.range("A1:A11").Font.Bold = True
        oSheet.range("A12:AD17").WrapText = True
        oSheet.range("A8:AD17").HorizontalAlignment = xlCenter
        oSheet.range("A8:AD17").VerticalAlignment = xlCenter
        oSheet.range("A3:AD11").HorizontalAlignment = xlLeft
        oSheet.range("A12:AD17").Borders(xlOutline).LineStyle = xlContinuous
        oSheet.range("A12:AD17").Borders(xlBottom).LineStyle = xlContinuous
        oSheet.range("A12:AD17").Borders(xlRight).LineStyle = xlContinuous
        oSheet.range("A12:AD17").Borders(xlTop).LineStyle = xlContinuous
End Sub
Sub RG23CIHeader()
oSheet.range("A1:S1").Select
        Selection.Merge
        oSheet.Rows.Cells(1, 1).Formula = "R.G.23 C PART - I"
        oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
        oSheet.range("A2:S2").Select
        Selection.Merge
        oSheet.Rows.Cells(2, 1).Formula = "Stock Account of 'Capital goods' for Use in or Relation to the Manufacturer if 'Final Products' for CENVAT Credit"
        oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter
        'oSheet.Range("A5:A9").Select
        'Selection.Merge
        'Party Address
        Dim mParty As String, mAdrl1 As String, mAdrl2 As String, mAdrl3 As String, mCIty As String, mEccno As String, mRange As String, mDiv As String
        
        mParty = FindValuenTfatSet("Select Name From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl1 = FindValuenTfatSet("Select Addrl1 From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl2 = FindValuenTfatSet("Select Addrl2 From " + mnTfatSet + ".Dbo.Tfatbranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl3 = FindValuenTfatSet("Select Addrl3 From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mCIty = FindValuenTfatSet("Select aCity +'-'+ aPin From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mEccno = FindValuenTfatSet("Select ECCno From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mRange = FindValuenTfatSet("Select Range   From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mDiv = FindValuenTfatSet("Select  Div  From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        
        'oSheet.Rows.Cells(3, 1).Formula = "Knack Packaging"
        oSheet.Rows.Cells(3, 1).Formula = mParty
        oSheet.Rows.Cells(4, 1).Formula = mAdrl1
        oSheet.Rows.Cells(5, 1).Formula = mAdrl2
        oSheet.Rows.Cells(6, 1).Formula = mAdrl3
        oSheet.Rows.Cells(7, 1).Formula = mCIty
        oSheet.Rows.Cells(8, 1).Formula = "ECC No. : " + mEccno
        oSheet.Rows.Cells(9, 1).Formula = "Range : " + mRange + "   " + "Div : " + mDiv
        Dim mFdate As String, mTDate As String
        
        mFdate = Format(frmExcise.DTPSDate.Value, "dd-MMM-yyyy")
        mTDate = Format(frmExcise.DTPEDate.Value, "dd-MMM-yyyy")
        oSheet.Rows.Cells(10, 1).Formula = "From Date : " + mFdate + "  " + "To Date : " + mTDate
        Dim mSel As String, mname As String
        If frmExcise.OBTariff.Value = True Then
            mname = FindValue("select ChapterHead from Tariffmaster where tariff='" + frmExcise.CmbCode.Text + "'")
            oSheet.Rows.Cells(11, 1).Formula = "Excise Tariff : " + frmExcise.CmbCode.Text + " - " + mname
        ElseIf frmExcise.OBGroup.Value = True Then
            oSheet.Rows.Cells(11, 1).Formula = "Product Name : " + frmExcise.CmbCode.Text
        End If
        oSheet.range("A2:D2").Select
        Selection.Merge
        ''pARTY aDDRESS OVER
        oSheet.range("A12:A16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 1).Formula = "Sr.No"
        oSheet.range("B12:B16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 2).Formula = "Date"
        'oSheet.Rows.Cells(8, 2).Select
        'ActiveCell.RowHeight = 45
        oSheet.range("C12:C16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 3).Formula = "Description of Input Received"
        oSheet.range("D12:D16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 4).Formula = "Sub Heading No."
        oSheet.range("E12:E16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 5).Formula = "Quantity Received"
        oSheet.range("F12:F16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 6).Formula = "Particulars of Invoice/AR1/Other approved documents,Bill Of Entry No. and Date"
        oSheet.range("G12:G16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 7).Formula = "Assesse Code No"
        oSheet.range("H12:H16").Select
        Selection.Merge
        
        oSheet.Rows.Cells(12, 8).Formula = "Name and Address of the Manufacturer/Importer/StockYard from Whom the inputs received "
        oSheet.range("I12:I16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 9).Formula = "Range/Division Custom House From Whose Jurisdiction the Inputs  Reveived"
        oSheet.range("J12:K14").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 10).Formula = "Issued for use in or in relation to the manufacturer of Final Product"
        oSheet.range("J15:J16").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 10).Formula = "Chit No. & Date"
        oSheet.range("K15:K16").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 11).Formula = "Quantity"
        oSheet.range("L12:M14").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 12).Formula = "Issued for Clearance as such on Payment of Duty"
        oSheet.range("L15:L16").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 12).Formula = "AR/Invoice/No and Date"
        oSheet.range("M15:M16").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 13).Formula = "Quantity"
        oSheet.range("N12:P14").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 14).Formula = "OtherWise"
        oSheet.range("N15:N16").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 15).Formula = "Document Particulars"
        oSheet.range("O15:O16").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 16).Formula = "Quantity"
        oSheet.range("Q12:Q16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 17).Formula = "Balance Quantity In Stock"
        oSheet.range("R12:R16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 18).Formula = "CentralExcise Offier's Intitial"
        oSheet.range("S12:S16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 19).Formula = "Remark GRN No."
        oSheet.Rows.Cells(17, 1).Formula = "1"
        oSheet.Rows.Cells(17, 2).Formula = "2"
        oSheet.Rows.Cells(17, 3).Formula = "3(a)"
        oSheet.Rows.Cells(17, 4).Formula = "3(b)"
        oSheet.Rows.Cells(17, 5).Formula = "4"
        oSheet.Rows.Cells(17, 6).Formula = "5"
        oSheet.Rows.Cells(17, 7).Formula = "6"
        oSheet.Rows.Cells(17, 8).Formula = "6(a)"
        oSheet.Rows.Cells(17, 9).Formula = "7"
        oSheet.Rows.Cells(17, 10).Formula = "8"
        oSheet.Rows.Cells(17, 11).Formula = "9"
        oSheet.Rows.Cells(17, 12).Formula = "10"
        oSheet.Rows.Cells(17, 13).Formula = "11"
        oSheet.Rows.Cells(17, 14).Formula = "12"
        oSheet.Rows.Cells(17, 15).Formula = "13"
        oSheet.Rows.Cells(17, 16).Formula = "14"
        oSheet.Rows.Cells(17, 17).Formula = "15"
        oSheet.Rows.Cells(17, 18).Formula = "16"
        oSheet.Rows.Cells(17, 19).Formula = "17"
        oSheet.range("A1:S11").Font.Bold = True
        oSheet.range("A12:S17").WrapText = True
        oSheet.range("A1:S2").HorizontalAlignment = xlCenter
        oSheet.range("A1:S2").VerticalAlignment = xlCenter
        oSheet.range("A12:S17").Borders(xlOutline).LineStyle = xlContinuous
        oSheet.range("A12:S17").Borders(xlBottom).LineStyle = xlContinuous
        oSheet.range("A12:S17").Borders(xlRight).LineStyle = xlContinuous
        oSheet.range("A12:S17").Borders(xlTop).LineStyle = xlContinuous
        End Sub
Sub FormIV()
        oSheet.Activate
                       
        oSheet.range("A1:M1").Select
        Selection.Merge
        oSheet.Rows.Cells(1, 1).Formula = "FORM - IV"
        oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
        'oSheet.Range("A2:Q2").Select
        'Selection.Merge
        oSheet.Rows.Cells(2, 1).Formula = "Company Name & Address "
        Dim mParty As String, mAdrl1 As String, mAdrl2 As String, mAdrl3 As String, mCIty As String, mEccno As String, mRange As String, mDiv As String
        
        mParty = FindValuenTfatSet("Select Name From " + mnTfatSet + ".Dbo.TfatBranch Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl1 = FindValuenTfatSet("Select Addrl1 From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl2 = FindValuenTfatSet("Select Addrl2 From " + mnTfatSet + ".Dbo.Tfatbranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl3 = FindValuenTfatSet("Select Addrl3 From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mCIty = FindValuenTfatSet("Select aCity +'-'+ aPin From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mEccno = FindValuenTfatSet("Select ECCno From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mRange = FindValuenTfatSet("Select Range   From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mDiv = FindValuenTfatSet("Select  Div  From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        
        oSheet.Rows.Cells(3, 1).Formula = mParty
        oSheet.Rows.Cells(4, 1).Formula = mAdrl1
        oSheet.Rows.Cells(5, 1).Formula = mAdrl2
        oSheet.Rows.Cells(6, 1).Formula = mAdrl3
        oSheet.Rows.Cells(7, 1).Formula = mCIty
        oSheet.Rows.Cells(8, 1).Formula = "ECC No. : " + mEccno
        oSheet.Rows.Cells(9, 1).Formula = "Range : " + mRange + "   " + "Div : " + mDiv
        Dim mFdate As String, mTDate As String
        
        mFdate = Format(frmExcise.DTPSDate.Value, "dd-MMM-yyyy")
        mTDate = Format(frmExcise.DTPEDate.Value, "dd-MMM-yyyy")
        oSheet.Rows.Cells(10, 1).Formula = "From Date : " + mFdate + "  " + "To Date : " + mTDate
        If frmExcise.OBCode.Value = True Then
            oSheet.Rows.Cells(11, 1).Formula = "Product Code : " + frmExcise.CmbCode.Text
        ElseIf frmExcise.OBName.Value = True Then
            oSheet.Rows.Cells(11, 1).Formula = "Product Name : " + frmExcise.CmbCode.Text
        ElseIf frmExcise.OBGroup.Value = True Then
            oSheet.Rows.Cells(11, 1).Formula = "Product Name : " + IName
        End If
        oSheet.range("A2:D2").Select
        Selection.Merge
        
        oSheet.Rows.Cells(13, 1).Formula = "Date"
        oSheet.range("A13:A14").Select
        Selection.Merge
        oSheet.Rows.Cells(13, 2).Formula = "Opening balance"
        oSheet.range("B13:B14").Select
        Selection.Merge
        oSheet.Rows.Cells(13, 3).Formula = "Qty Received"
        oSheet.range("C13:C14").Select
        Selection.Merge
        oSheet.Rows.Cells(13, 4).Formula = "Total"
        oSheet.range("D13:D14").Select
        Selection.Merge
        oSheet.Rows.Cells(13, 5).Formula = "Quantity Used in Manufacture of."
        oSheet.range("E13:F13").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 5).Formula = "Exciseable Goods"
        oSheet.range("E14:E14").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 6).Formula = "Other"
        oSheet.range("F14:F14").Select
        Selection.Merge
        oSheet.Rows.Cells(13, 7).Formula = "Quantity otherwise disposed of  "
        oSheet.range("G13:H13").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 7).Formula = "Nature of Disposal"
        oSheet.range("G14:G14").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 8).Formula = "Quantity"
        oSheet.range("G15:G15").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 9).Formula = "Quantity Waste \ Distroyed"
        oSheet.range("I13:I14").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 10).Formula = "Closing Balance"
        oSheet.range("J13:J14").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 11).Formula = "Quantity of Excisable goods Manufactured"
        oSheet.range("K13:K14").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 12).Formula = "Remarks"
        oSheet.range("L13:L14").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 13).Formula = "Authorised Signature"
        oSheet.range("M13:M14").Select
        Selection.Merge
        
        
        oSheet.range("A1:M13").Font.Bold = True
        oSheet.range("A1:M14").Font.Bold = True
        oSheet.range("A13:M13").WrapText = True
        oSheet.range("A14:M13").WrapText = True
        oSheet.range("A1:M13").VerticalAlignment = xlCenter
        
        oSheet.range("A12:M12").Borders(xlBottom).LineStyle = xlContinuous
        oSheet.range("A13:M13").Borders(xlOutline).LineStyle = xlContinuous
        oSheet.range("A13:M13").Borders(xlBottom).LineStyle = xlContinuous
        oSheet.range("A14:M14").Borders(xlOutline).LineStyle = xlContinuous
        oSheet.range("A14:M14").Borders(xlBottom).LineStyle = xlContinuous
        oSheet.range("A14:N14").Borders(xlOutline).LineStyle = xlContinuous
        oSheet.range("A14:N13").Borders(xlOutline).LineStyle = xlContinuous
End Sub
Public Function FindValue(ByVal mSqlStr As String)
    Dim rs As New ADODB.Recordset
    FindValue = ""
    rs.CursorLocation = adUseClient
    rs.Open mSqlStr, cnt, adOpenStatic, adLockReadOnly, adCmdText
    If rs.EOF = False Then
    FindValue = rs.Fields(0)
    End If
    rs.Close
    If IsNull(FindValue) = True Then FindValue = ""
End Function


Public Function FindValuenTfatSet(ByVal mSqlStr As String)
    Dim rs As New ADODB.Recordset
    FindValuenTfatSet = ""
    rs.CursorLocation = adUseClient
    rs.Open mSqlStr, mConn, adOpenStatic, adLockReadOnly, adCmdText
    If rs.EOF = False Then
    FindValuenTfatSet = rs.Fields(0)
    End If
    rs.Close
End Function

Public Function RG1() 'oSheet.Rows.Cells(R + 1, 20).Value = Val(Lfield)
                'oSheet.Rows.Cells(R + 1, 20).Font.Bold = Trsue
        '**********
End Function

Sub AnnxIVHeading()
        oSheet.Activate
        oSheet.range("A1:O1").Select
        Selection.Merge
        oSheet.range("A2:O2").Select
        Selection.Merge
        oSheet.range("A3:O3").Select
        Selection.Merge
        oSheet.Rows.Cells(1, 1).Formula = "ANNEXURE - IV"
        oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
        oSheet.Rows.Cells(2, 1).Formula = "Account of Removal of inputs or partially processed goods Under Sub Rule 4 of CENVAT Credit Rules, 2002"
        oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter
        oSheet.Rows.Cells(3, 1).Formula = "(To be maintained by assessee who sends raw materials/semifinished goods.)"
        oSheet.Rows.Cells(3, 1).HorizontalAlignment = xlCenter
        
        oSheet.Rows.Cells(4, 1).Formula = "Company Name & Address "
        
        Dim mParty As String, mAdrl1 As String, mAdrl2 As String, mAdrl3 As String, mCIty As String, mEccno As String, mRange As String, mDiv As String
        
        
        mParty = FindValuenTfatSet("Select Name From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "'")
        mAdrl1 = FindValuenTfatSet("Select Addrl1 From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "'")
        mAdrl2 = FindValuenTfatSet("Select Addrl2 From " + mnTfatSet + ".Dbo.Tfatbranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "'")
        mAdrl3 = FindValuenTfatSet("Select Addrl3 From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "'")
        mCIty = FindValuenTfatSet("Select aCity +'-'+ aPin From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "'")
        mEccno = FindValuenTfatSet("Select ECCno From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "'")
        mRange = FindValuenTfatSet("Select Range   From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "'")
        mDiv = FindValuenTfatSet("Select  Div  From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "'")
        
        oSheet.Rows.Cells(5, 1).Formula = mParty
        oSheet.Rows.Cells(6, 1).Formula = mAdrl1
        oSheet.Rows.Cells(7, 1).Formula = mAdrl2 + ", " + mAdrl3
        oSheet.Rows.Cells(8, 1).Formula = mCIty
        oSheet.Rows.Cells(9, 1).Formula = "ECC No. : " + mEccno
        oSheet.Rows.Cells(10, 1).Formula = "Range : " + mRange + "   " + "Div : " + mDiv
        Dim mFdate As String, mTDate As String
        mFdate = Format(frmExcise.DTPSDate.Value, "dd-MMM-yyyy")
        mTDate = Format(frmExcise.DTPEDate.Value, "dd-MMM-yyyy")
        oSheet.Rows.Cells(11, 1).Formula = "From Date : " + mFdate + "  " + "To Date : " + mTDate
        'oSheet.Range("A2:D2").Select
        'Selection.Merge
        oSheet.Rows.Cells(12, 1).Formula = "Date of issue"
        oSheet.Rows.Cells(15, 1).Formula = "1"
        oSheet.range("A12:A14").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 2).Formula = "Description of Goods (Input)"
        oSheet.Rows.Cells(15, 2).Formula = "2"
        oSheet.range("B12:B14").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 3).Formula = "Tariff Classification"
        oSheet.Rows.Cells(15, 3).Formula = "3"
        'oSheet.Rows.Cells(13, 3).Formula = "Tariff Head"
        oSheet.range("C12:C14").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 4).Formula = "Qty. Removed Weight/Numbers/Pieces/Units       "
        oSheet.Rows.Cells(15, 4).Formula = "4"
        'oSheet.Rows.Cells(13, 4).Formula = "Tariff No.(Code)"
        oSheet.range("D12:D14").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 5).Formula = "Identification Marks If Any "
        oSheet.Rows.Cells(15, 5).Formula = "5"
        oSheet.range("E12:E14").Select
        Selection.Merge
        'oSheet.Rows.Cells(13, 6).Formula = "Identification marks if any"
        oSheet.Rows.Cells(12, 6).Formula = "Premises/Factory To Which Remove"
        oSheet.Rows.Cells(15, 6).Formula = "6"
        oSheet.range("F12:F14").Select
        Selection.Merge
        'oSheet.Rows.Cells(13, 7).Formula = "Premises / Factory To Which Remove"
        oSheet.Rows.Cells(12, 7).Formula = "Challan No. & Date"
        oSheet.Rows.Cells(15, 7).Formula = "7"
        oSheet.range("G12:G14").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 8).Formula = "Nature of Processing Required"
        oSheet.Rows.Cells(15, 8).Formula = "8"
        oSheet.range("H12:H14").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 9).Formula = "Date of receipt of processed inputs"
        oSheet.Rows.Cells(15, 9).Formula = "9"
        oSheet.range("I12:I14").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 10).Formula = "Qty of Processed/Finished Goods Recd. with wt./length/Pieces units"
        oSheet.Rows.Cells(15, 10).Formula = "10"
        oSheet.range("J12:J14").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 11).Formula = "Different Beetween Colm.No.4 & 10"
        oSheet.Rows.Cells(15, 11).Formula = "11"
        oSheet.range("K12:K14").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 12).Formula = "Qty.Of Waste Material Recd.Back "
        oSheet.Rows.Cells(15, 12).Formula = "12"
        oSheet.range("L12:L14").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 13).Formula = "Inv.No.& Date"
        oSheet.range("M12:M14").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 13).Formula = "13"
        
        oSheet.Rows.Cells(12, 14).Formula = "Party Pay Of Duty on Shrt Waste if any or Made Of Disp.     "
        oSheet.range("N12:N14").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 14).Formula = "14"
        
        oSheet.Rows.Cells(12, 15).Formula = "Int. Of The Mfg"
        oSheet.range("O12:O14").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 15).Formula = "15"
        'oSheet.Rows.Cells(13, 16).Formula = "Int. of the Mfg."
        'oSheet.Range("P13:P14").Select
        'Selection.Merge
        
        
'        oSheet.range("A1:O12").Font.Bold = True
'        oSheet.range("A1:O14").Font.Bold = True
        oSheet.range("A12:O14").WrapText = True
        oSheet.range("A1:O12").VerticalAlignment = xlCenter
        
        oSheet.range("A11:O11").Borders(xlBottom).LineStyle = xlContinuous
        'oSheet.range("A11:O14").Borders(xlOutline).LineStyle = xlContinuous
        'oSheet.range("A11:O11").Borders(xlBottom).LineStyle = xlContinuous
        oSheet.range("A14:O14").Borders(xlOutline).LineStyle = xlContinuous
        oSheet.range("A14:O12").Borders(xlBottom).LineStyle = xlContinuous
        oSheet.range("A14:P14").Borders(xlOutline).LineStyle = xlContinuous
        oSheet.range("A12:P12").Borders(xlOutline).LineStyle = xlContinuous
        oSheet.range("A13:P13").Borders(xlOutline).LineStyle = xlContinuous
        oSheet.range("A12:P12").Borders(xlOutline).LineStyle = xlContinuous
End Sub


Sub AnnxVHeading()
        oSheet.Activate
        oSheet.range("A1:O1").Select
        Selection.Merge
        oSheet.Rows.Cells(1, 1).Formula = "Form ANNEXURE - V"
        oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
        
        oSheet.range("A2:O2").Select
        Selection.Merge
        oSheet.Rows.Cells(2, 1).Formula = "MODVAT - Account of Receipt of Inputs or Partialy Processed goods under sub Rule 5a of Rule 4 or CENVAT Credit Tules 2002 (To Be Maintained by Job Worker/Processor)"
        oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter
        
        oSheet.range("A3:O3").Select
        Selection.Merge
        oSheet.Rows.Cells(3, 1).Formula = "CENVAT Credit Register"
        oSheet.Rows.Cells(3, 1).HorizontalAlignment = xlCenter
        
        'oSheet.Range("A2:Q2").Select
        'Selection.Merge
        oSheet.Rows.Cells(4, 1).Formula = "Name of the Factory with Address and Registration No."
        
        Dim mParty As String, mAdrl1 As String, mAdrl2 As String, mAdrl3 As String, mCIty As String, mEccno As String, mRange As String, mDiv As String
        
        mParty = FindValuenTfatSet("Select Name From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl1 = FindValuenTfatSet("Select Addrl1 From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl2 = FindValuenTfatSet("Select Addrl2 From " + mnTfatSet + ".Dbo.Tfatbranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl3 = FindValuenTfatSet("Select Addrl3 From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mCIty = FindValuenTfatSet("Select aCity +'-'+ aPin From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mEccno = FindValuenTfatSet("Select ECCno From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mRange = FindValuenTfatSet("Select Range   From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mDiv = FindValuenTfatSet("Select  Div  From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        'oSheet.Rows.Cells(5, 1).Formula = "Knack Packaging"
        oSheet.Rows.Cells(5, 1).Formula = mParty
        oSheet.Rows.Cells(5, 12).Formula = "Obtained From"
        oSheet.Rows.Cells(6, 1).Formula = mAdrl1
        oSheet.Rows.Cells(6, 12).Formula = "Commissionerate : AHMEDABAD-III"
        oSheet.Rows.Cells(7, 1).Formula = mAdrl2 + " " + mAdrl3 + ""
        oSheet.Rows.Cells(7, 12).Formula = "Division : II, KALOL"
        oSheet.Rows.Cells(8, 1).Formula = mCIty + ""
        oSheet.Rows.Cells(8, 12).Formula = "Circle : "
        oSheet.Rows.Cells(9, 1).Formula = "ECC No. : " + mEccno + ""
        oSheet.Rows.Cells(9, 12).Formula = "Range : AR-II KALOL, DIST. GANDHINAGAR"
        Dim mFdate As String, mTDate As String
        mFdate = Format(frmExcise.DTPSDate.Value, "dd-MMM-yyyy")
        mTDate = Format(frmExcise.DTPEDate.Value, "dd-MMM-yyyy")
        oSheet.Rows.Cells(10, 1).Formula = "From Date : " + mFdate + "  " + "To Date : " + mTDate
        oSheet.Rows.Cells(12, 1).Formula = "Party Name : " + frmExcise.CmbCode.Text + ""
        'oSheet.Range("A2:D2").Select
        'Selection.Merge
        oSheet.Rows.Cells(13, 1).Formula = "Sr. No."
        oSheet.Rows.Cells(15, 1).Formula = "0"
        oSheet.range("A13:A14").Select
        Selection.Merge
        
        oSheet.range("A13").ColumnWidth = 5
        oSheet.Rows.Cells(13, 2).Formula = "Date of Receipt"
        oSheet.Rows.Cells(15, 2).Formula = "1"
        oSheet.range("A13:A14").Select
        Selection.Merge
        
        oSheet.range("B13").ColumnWidth = 10
        oSheet.Rows.Cells(13, 3).Formula = "Challan No & Date"
        oSheet.Rows.Cells(15, 3).Formula = "2"
        oSheet.range("B13:B14").Select
        Selection.Merge
        
        oSheet.range("C13").ColumnWidth = 8
        oSheet.Rows.Cells(13, 4).Formula = "Description of Goods"
        oSheet.Rows.Cells(15, 4).Formula = "3"
        'oSheet.Rows.Cells(13, 3).Formula = "Tariff Head"
        oSheet.range("C13:C14").Select
        Selection.Merge
        
        oSheet.range("D13").ColumnWidth = 15
        oSheet.Rows.Cells(13, 5).Formula = "Tariff Heading Sub-Heading"
        oSheet.Rows.Cells(15, 5).Formula = "4"
        'oSheet.Rows.Cells(13, 4).Formula = "Tariff No.(Code)"
        oSheet.range("D13:D14").Select
        Selection.Merge
        
        oSheet.range("E13").ColumnWidth = 10
        oSheet.Rows.Cells(13, 6).Formula = "Total Received With wt./length piece\units"
        oSheet.Rows.Cells(15, 6).Formula = "5"
        oSheet.range("E13:E14").Select
        Selection.Merge
        
        oSheet.range("F13").ColumnWidth = 10
        oSheet.Rows.Cells(13, 7).Formula = "Identification marks, if any"
        oSheet.Rows.Cells(15, 7).Formula = "6"
        oSheet.range("F13:F14").Select
        Selection.Merge
        
        oSheet.range("G13").ColumnWidth = 8
        oSheet.Rows.Cells(13, 8).Formula = "Nature of Processing"
        oSheet.Rows.Cells(15, 8).Formula = "7"
        oSheet.range("G13:G14").Select
        Selection.Merge
        
        oSheet.range("H13").ColumnWidth = 10
        oSheet.Rows.Cells(13, 9).Formula = "Qty of inputs Obtained after Processing"
        oSheet.Rows.Cells(15, 9).Formula = "8"
        oSheet.range("H13:H14").Select
        Selection.Merge
        
        oSheet.range("I13").ColumnWidth = 8
        oSheet.Rows.Cells(13, 10).Formula = "Waste Obtained if any,"
        oSheet.Rows.Cells(15, 10).Formula = "9"
        oSheet.range("I13:I14").Select
        Selection.Merge
        
        oSheet.range("J13").ColumnWidth = 8
        oSheet.Rows.Cells(13, 11).Formula = "Loose or Gain in Processing"
        oSheet.Rows.Cells(15, 11).Formula = "10"
        oSheet.range("J13:J14").Select
        Selection.Merge
        
        oSheet.range("K13").ColumnWidth = 8
        oSheet.Rows.Cells(13, 12).Formula = "Qty of Processed goods retured to original menufacturer/another job worked/cleared on payment of duty "
        oSheet.Rows.Cells(15, 12).Formula = "11"
        oSheet.range("K13:K14").Select
        Selection.Merge
        
        oSheet.range("L13").ColumnWidth = 8
        oSheet.Rows.Cells(13, 13).Formula = "Waste returned if any,"
        oSheet.Rows.Cells(15, 13).Formula = "12"
        oSheet.range("L13:L14").Select
        Selection.Merge
        
        oSheet.range("M13").ColumnWidth = 10
        oSheet.Rows.Cells(13, 14).Formula = "Invoice No.& Date of particulers of payment of duty"
        oSheet.range("M13:M14").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 14).Formula = "13"
        
        oSheet.range("N13").ColumnWidth = 12
        oSheet.Rows.Cells(13, 15).Formula = "Initial of Processor"
        oSheet.range("N13:N14").Select
        Selection.Merge
        
        oSheet.Rows.Cells(15, 15).Formula = "14"
        oSheet.range("O13:O14").Select
        Selection.Merge
        
        'oSheet.Rows.Cells(13, 15).Formula = "Int. Of The Mfg"
        'oSheet.Range("O13:O14").Select
        'Selection.Merge
        'oSheet.Rows.Cells(15, 15).Formula = "15"
        'oSheet.Rows.Cells(13, 16).Formula = "Int. of the Mfg."
        'oSheet.Range("P13:P14").Select
        'Selection.Merge
        
        
        oSheet.range("A1:O13").Font.Bold = True
        oSheet.range("A1:O14").Font.Bold = True
        oSheet.range("A14:O13").WrapText = True
       ' oSheet.Range("A14:P14").WrapText = True
        oSheet.range("A1:O13").VerticalAlignment = xlCenter
        oSheet.range("A12:O13").Borders(xlBottom).LineStyle = xlContinuous
        oSheet.range("A13:P15").Borders(xlOutline).LineStyle = xlContinuous
        oSheet.range("A13:O13").Borders(xlBottom).LineStyle = xlContinuous
        oSheet.range("A15:P15").Borders(xlOutline).LineStyle = xlContinuous
        oSheet.range("A15:O15").Borders(xlBottom).LineStyle = xlContinuous
        oSheet.range("A15:P15").Borders(xlOutline).LineStyle = xlContinuous
        oSheet.range("A13:P15").Borders(xlOutline).LineStyle = xlContinuous
End Sub

Sub AnnxVIIIHeading()
        oSheet.Activate
        oSheet.range("A1:U1").Select
        Selection.Merge
        oSheet.range("A2:U2").Select
        Selection.Merge
        oSheet.range("A3:U3").Select
        Selection.Merge
        
        oSheet.Rows.Cells(1, 1).Formula = "ANNEXURE - VIII"
        oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
        oSheet.Rows.Cells(2, 1).Formula = "FORM V  (Rules,97,97-A,173 H,173-M)"
        oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter
        oSheet.Rows.Cells(3, 1).Formula = "Account of duty paid goods received for reprocessing and repaird"
        oSheet.Rows.Cells(3, 1).HorizontalAlignment = xlCenter
        'oSheet.Range("A2:Q2").Select
        'Selection.Merge
        oSheet.Rows.Cells(4, 1).Formula = "Company Name & Address "
        
        Dim mParty As String, mAdrl1 As String, mAdrl2 As String, mAdrl3 As String, mCIty As String, mEccno As String, mRange As String, mDiv As String
        
        
        mParty = FindValuenTfatSet("Select Name From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl1 = FindValuenTfatSet("Select Addrl1 From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl2 = FindValuenTfatSet("Select Addrl2 From " + mnTfatSet + ".Dbo.Tfatbranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl3 = FindValuenTfatSet("Select Addrl3 From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mCIty = FindValuenTfatSet("Select aCity +'-'+ aPin From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mEccno = FindValuenTfatSet("Select ECCno From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mRange = FindValuenTfatSet("Select Range   From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mDiv = FindValuenTfatSet("Select  Div  From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        oSheet.Rows.Cells(5, 1).Formula = mParty
        oSheet.Rows.Cells(6, 1).Formula = mAdrl1
        oSheet.Rows.Cells(7, 1).Formula = mAdrl2
        oSheet.Rows.Cells(8, 1).Formula = mAdrl3
        oSheet.Rows.Cells(9, 1).Formula = mCIty
        oSheet.Rows.Cells(10, 1).Formula = "ECC No. : " + mEccno
        oSheet.Rows.Cells(11, 1).Formula = "Range : " + mRange + "   " + "Div : " + mDiv
        Dim mFdate As String, mTDate As String
        mFdate = Format(frmExcise.DTPSDate.Value, "dd-MMM-yyyy")
        mTDate = Format(frmExcise.DTPEDate.Value, "dd-MMM-yyyy")
        oSheet.Rows.Cells(12, 1).Formula = "From Date : " + mFdate + "  " + "To Date : " + mTDate
        
        oSheet.range("A13:G13").Select
        Selection.Merge
        oSheet.Rows.Cells(13, 1).Formula = "Receipt"
        oSheet.Rows.Cells(13, 1).HorizontalAlignment = xlCenter
        
        oSheet.range("H13:L13").Select
        Selection.Merge
        oSheet.Rows.Cells(13, 8).Formula = "Details of reprocessing/repairs"
        oSheet.Rows.Cells(13, 8).HorizontalAlignment = xlCenter
        
        oSheet.range("M13:U13").Select
        Selection.Merge
        oSheet.Rows.Cells(13, 13).Formula = "Issues"
        oSheet.Rows.Cells(13, 13).HorizontalAlignment = xlCenter
        
        oSheet.range("A14:A20").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 1).Formula = "Date of Entry"
        oSheet.Rows.Cells(21, 1).Formula = "1"
        
        oSheet.range("B14:B20").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 2).Formula = "From whom received"
        oSheet.Rows.Cells(21, 2).Formula = "2"
        
        oSheet.range("C14:C20").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 3).Formula = "Description of goods"
        oSheet.Rows.Cells(21, 3).Formula = "3"
        
        oSheet.range("D14:D20").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 4).Formula = "Brand name with identifying mark of number if any"
        oSheet.Rows.Cells(21, 4).Formula = "4"
        
        oSheet.range("E14:F19").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 5).Formula = "Quantity received"
        oSheet.Rows.Cells(20, 5).Formula = "(Kgs)"
        oSheet.Rows.Cells(20, 6).Formula = "(Nos)"
        oSheet.Rows.Cells(21, 5).Formula = "5"
        oSheet.Rows.Cells(21, 6).Formula = "6"
        
        oSheet.range("G14:G20").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 7).Formula = "Signature of the assessee or his authorised agent"
        oSheet.Rows.Cells(21, 7).Formula = "7"
        
        oSheet.range("H14:H20").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 8).Formula = "Quantity recovered after reprocessing"
        oSheet.Rows.Cells(21, 8).Formula = "8"
        
        oSheet.range("I14:I20").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 9).Formula = "Description of exciseable components used, if any"
        oSheet.Rows.Cells(21, 9).Formula = "9"
        
        oSheet.range("J14:L19").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 10).Formula = "Amount of duty paid on the components with No. & Date of Invoice"
        oSheet.Rows.Cells(20, 10).Formula = "EXC Amt"
        oSheet.Rows.Cells(20, 11).Formula = "CESS"
        oSheet.Rows.Cells(20, 12).Formula = "SHECESS"
        oSheet.Rows.Cells(21, 10).Formula = "10"
        oSheet.Rows.Cells(21, 11).Formula = "11"
        oSheet.Rows.Cells(21, 12).Formula = "12"
        
        
        oSheet.range("M14:M20").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 13).Formula = "Date"
        oSheet.Rows.Cells(21, 13).Formula = "13"
        
        oSheet.range("N14:N20").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 14).Formula = "No.and date of invoice"
        oSheet.Rows.Cells(21, 14).Formula = "14"
        
        oSheet.range("O14:P19").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 15).Formula = "Quantity"
        oSheet.Rows.Cells(20, 15).Formula = "(Kgs)"
        oSheet.Rows.Cells(20, 16).Formula = "(Nos)"
        oSheet.Rows.Cells(21, 15).Formula = "15"
        oSheet.Rows.Cells(21, 16).Formula = "16"
        
        oSheet.range("Q14:Q20").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 17).Formula = "Remarks"
        oSheet.Rows.Cells(21, 17).Formula = "17"
        
        oSheet.range("R14:R20").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 18).Formula = "Signature of the assessee or his authorised agent"
        oSheet.Rows.Cells(21, 18).Formula = "18"
        
        oSheet.range("S14:U19").Select
        Selection.Merge
        oSheet.Rows.Cells(14, 19).Formula = "Refund granted if any of the duty"
        oSheet.Rows.Cells(20, 19).Formula = "EXC Amt"
        oSheet.Rows.Cells(20, 20).Formula = "CESS"
        oSheet.Rows.Cells(20, 21).Formula = "SHE CESS"
        oSheet.Rows.Cells(21, 19).Formula = "19"
        oSheet.Rows.Cells(21, 20).Formula = "20"
        oSheet.Rows.Cells(21, 21).Formula = "21"
        
        oSheet.range("A1:U21").Font.Bold = True
        oSheet.range("A14:U20").WrapText = True
        oSheet.range("A14:U21").VerticalAlignment = xlCenter
        
        oSheet.range("A13:U13").Borders(xlBottom).LineStyle = xlContinuous
        oSheet.range("A13:U13").Borders(xlOutline).LineStyle = xlContinuous
        oSheet.range("A12:U12").Borders(xlBottom).LineStyle = xlContinuous
        oSheet.range("V13:V21").Borders(xlOutline).LineStyle = xlContinuous
        oSheet.range("A14:U20").Borders(xlBottom).LineStyle = xlContinuous
        oSheet.range("A14:U21").Borders(xlOutline).LineStyle = xlContinuous
        oSheet.range("A21:U21").Borders(xlBottom).LineStyle = xlContinuous
End Sub

