VERSION 5.00
'Object Offset: 457205
Begin VB.Form FrmContractor
     BackColor = 12648447  ' GuiOpcode: 3 Offset Dec: 413160
     ScaleMode = 1  ' GuiOpcode: 25 Offset Dec: 413165
     WhatsThisButton = -1  ' GuiOpcode: 66 Offset Dec: 413168
     BorderStyle = 1  ' GuiOpcode: 34 Offset Dec: 413170
     LinkTopic = "Form1"  ' GuiOpcode: 36 Offset Dec: 413177
     MaxButton = -1  ' GuiOpcode: 38 Offset Dec: 413186
     MinButton = -1  ' GuiOpcode: 39 Offset Dec: 413188
     ControlBox = -1  ' GuiOpcode: 40 Offset Dec: 413190
     ClientLeft = 12
     ClientTop = 12
     ClientWidth = 6540
     ClientHeight = 6048
     Appearance = 0  ' GuiOpcode: 65 Offset Dec: 413209
     StartUpPosition = 3  ' GuiOpcode: 70 Offset Dec: 413211
     'Object Offset: 413214
     Begin VB.Combobox CmbLocation
          BackColor = 12632319  ' GuiOpcode: 3 Offset Dec: 413235
          Left = 2040
          Top = 2280
          Height = 390
          Width = 4335
          TabIndex = 12  ' GuiOpcode: 19 Offset Dec: 413249
          List = "!"  ' GuiOpcode: 22 Offset Dec: 413252
          Name = ""  ' GuiOpcode: 0 Offset Dec: 413257
          Name = "ê_"  ' GuiOpcode: 0 Offset Dec: 413261
          Text = "ebuchet MS+"  ' GuiOpcode: 12 Offset Dec: 413269
     End
     'Object Offset: 413285
     Begin VB.Combobox CmbContractor
          BackColor = 12632319  ' GuiOpcode: 3 Offset Dec: 413308
          Left = 2040
          Top = 1800
          Height = 390
          Width = 4335
          TabIndex = 11  ' GuiOpcode: 19 Offset Dec: 413322
          List = "!"  ' GuiOpcode: 22 Offset Dec: 413325
          Name = ""  ' GuiOpcode: 0 Offset Dec: 413330
          Name = "ê_"  ' GuiOpcode: 0 Offset Dec: 413334
          Text = "ebuchet MS+"  ' GuiOpcode: 12 Offset Dec: 413342
     End
     'Object Offset: 413358
     Begin VB.Combobox dbcYr
          BackColor = 12632319  ' GuiOpcode: 3 Offset Dec: 413373
          Left = 2025
          Top = 1320
          Height = 390
          Width = 1095
          Text = "Combo1"  ' GuiOpcode: 12 Offset Dec: 413387
          TabIndex = 8  ' GuiOpcode: 19 Offset Dec: 413397
          List = "199519961997199819992000200120022003200420052"  ' GuiOpcode: 22 Offset Dec: 413400
          OLEDragMode = 1078  ' GuiOpcode: 48 Offset Dec: 413475
          Name = "07"  ' GuiOpcode: 0 Offset Dec: 413478
          Locked = -1  ' GuiOpcode: 50 Offset Dec: 413485
          OLEDragMode = 1080  ' GuiOpcode: 48 Offset Dec: 413487
          Name = "09"  ' GuiOpcode: 0 Offset Dec: 413490
          Locked = -1  ' GuiOpcode: 50 Offset Dec: 413497
          OLEDropMode = 1072  ' GuiOpcode: 49 Offset Dec: 413499
          Name = "11"  ' GuiOpcode: 0 Offset Dec: 413502
          Locked = -1  ' GuiOpcode: 50 Offset Dec: 413509
          OLEDropMode = 1074  ' GuiOpcode: 49 Offset Dec: 413511
          Name = "13"  ' GuiOpcode: 0 Offset Dec: 413514
          Locked = -1  ' GuiOpcode: 50 Offset Dec: 413521
          OLEDropMode = 1076  ' GuiOpcode: 49 Offset Dec: 413523
          Name = "15"  ' GuiOpcode: 0 Offset Dec: 413526
          Locked = -1  ' GuiOpcode: 50 Offset Dec: 413533
          OLEDropMode = 1078  ' GuiOpcode: 49 Offset Dec: 413535
          Name = "17"  ' GuiOpcode: 0 Offset Dec: 413538
          Locked = -1  ' GuiOpcode: 50 Offset Dec: 413545
          OLEDropMode = 1080  ' GuiOpcode: 49 Offset Dec: 413547
          Name = "19"  ' GuiOpcode: 0 Offset Dec: 413550
          Locked = -1  ' GuiOpcode: 50 Offset Dec: 413557
          Locked = -1  ' GuiOpcode: 50 Offset Dec: 413559
          ForeColor = 842019328  ' GuiOpcode: 4 Offset Dec: 413561
          OLEDropMode = 4  ' GuiOpcode: 49 Offset Dec: 413566
          Locked = -1  ' GuiOpcode: 50 Offset Dec: 413569
          Locked = -1  ' GuiOpcode: 50 Offset Dec: 413571
          ForeColor = 842019328  ' GuiOpcode: 4 Offset Dec: 413573
          TopIndex = 4  ' GuiOpcode: 51 Offset Dec: 413578
          Locked = -1  ' GuiOpcode: 50 Offset Dec: 413581
          Locked = -1  ' GuiOpcode: 50 Offset Dec: 413583
          ForeColor = 842019328  ' GuiOpcode: 4 Offset Dec: 413585
          Locked = -1  ' GuiOpcode: 50 Offset Dec: 413607
          ForeColor = 842019328  ' GuiOpcode: 4 Offset Dec: 413609
          ForeColor = 858796544  ' GuiOpcode: 4 Offset Dec: 413615
          OLEDragMode = 9249  ' GuiOpcode: 48 Offset Dec: 413620
          Name = "0"  ' GuiOpcode: 0 Offset Dec: 413623
          Style = 0  ' GuiOpcode: 1 Offset Dec: 413632
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413634
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413637
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413640
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413643
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413646
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413649
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413652
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413655
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413658
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413661
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413664
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413667
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413670
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413673
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413676
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413679
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413682
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413685
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413688
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413691
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413694
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413697
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413700
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413703
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413706
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413709
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413712
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413715
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413718
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413721
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413724
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413727
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413730
          OLEDragMode = 294  ' GuiOpcode: 48 Offset Dec: 413733
          Name = "êê_"  ' GuiOpcode: 0 Offset Dec: 413736
          Text = "ebuchet MS+"  ' GuiOpcode: 12 Offset Dec: 413745
     End
     'Object Offset: 413761
     Begin VB.Combobox dbcMonth
          Style = 2  ' GuiOpcode: 1 Offset Dec: 413779
          BackColor = 12632319  ' GuiOpcode: 3 Offset Dec: 413781
          Left = 2055
          Top = 840
          Height = 390
          Width = 795
          Text = ""  ' GuiOpcode: 12 Offset Dec: 413795
          List = "JanFebMarApr"  ' GuiOpcode: 22 Offset Dec: 413799
          BackColor = 1853180416  ' GuiOpcode: 3 Offset Dec: 413829
          BackColor = 1819625984  ' GuiOpcode: 3 Offset Dec: 413834
          BackColor = 1735737600  ' GuiOpcode: 3 Offset Dec: 413839
          BackColor = 1885688576  ' GuiOpcode: 3 Offset Dec: 413844
          BackColor = 1952665344  ' GuiOpcode: 3 Offset Dec: 413849
          BackColor = 1987005952  ' GuiOpcode: 3 Offset Dec: 413854
          BackColor = 1667580928  ' GuiOpcode: 3 Offset Dec: 413859
          ItemData = 196620  ' GuiOpcode: 33 Offset Dec: 413864
          Style = 0  ' GuiOpcode: 1 Offset Dec: 413869
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413871
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413874
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413877
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413880
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413883
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413886
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413889
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413892
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413895
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413898
          OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 413901
          OLEDragMode = 294  ' GuiOpcode: 48 Offset Dec: 413904
          Name = "êê_"  ' GuiOpcode: 0 Offset Dec: 413907
          Text = "ebuchet MS+"  ' GuiOpcode: 12 Offset Dec: 413916
     End
     'Object Offset: 413932
     Begin VB.PictureBox Picture1
          BackColor = 8780529  ' GuiOpcode: 1 Offset Dec: 413950
          ForeColor = -2147483640  ' GuiOpcode: 4 Offset Dec: 413955
          Left = 0
          Top = 0
          Height = 560
          Width = 9015
          TabIndex = 0  ' GuiOpcode: 18 Offset Dec: 413969
          ScaleMode = 1  ' GuiOpcode: 26 Offset Dec: 413972
          FillColor = 16637092  ' GuiOpcode: 31 Offset Dec: 413977
          Appearance = 0  ' GuiOpcode: 59 Offset Dec: 413982
          'Object Offset: 413985
          Begin XButtons.XButton cmdClose 'Length:2280
          End
          'Object Offset: 416266
          Begin VB.Label Label8
               Caption = "Contractor Days Entry"  ' GuiOpcode: 1 Offset Dec: 416282
               ForeColor = -2147483640  ' GuiOpcode: 4 Offset Dec: 416307
               Left = 120
               Top = 105
               Height = 255
               Width = 4215
               TabIndex = 2  ' GuiOpcode: 18 Offset Dec: 416321
               BackStyle = 0  ' GuiOpcode: 31 Offset Dec: 416324
                    BeginProperty Font
                         Name = "Trebuchet MS"
                         Size = 9.6
                         Charset = 0
                         Weight = 700
                         Italic = 0
                         Underline = 0
                         Strikethrough = 0
                    EndProperty
          End
     End
     'Object Offset: 416352
     Begin XButtons.XButton cmdCancel 'Length:2271
     End
     'Object Offset: 418624
     Begin XButtons.XButton cmdSave 'Length:1645
     End
     'Object Offset: 420270
     Begin XButtons.XButton XButton2 'Length:1646
     End
     'Object Offset: 421917
     Begin VB.PictureBox 
     End
     'Object Offset: 287809
Begin VB.MDIForm FrmMain

'Generated by Semi VB Decompiler -vbgamer45
Sub OpenRsAdd()
End Sub
Sub NullValueCheck()
End Sub
