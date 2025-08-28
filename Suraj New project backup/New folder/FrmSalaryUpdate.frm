VERSION 5.00
'Object Offset: 457205
Begin VB.Form FrmSalaryUpdate
     BackColor = 12648447  ' GuiOpcode: 3 Offset Dec: 321234
     ScaleMode = 1  ' GuiOpcode: 25 Offset Dec: 321239
     WhatsThisButton = -1  ' GuiOpcode: 66 Offset Dec: 321242
     DrawMode = 8718  ' GuiOpcode: 31 Offset Dec: 321244
     Caption = "ˇˇˇ$"  ' GuiOpcode: 1 Offset Dec: 321247
     StartUpPosition = 111  ' GuiOpcode: 70 Offset Dec: 321256
     KeyPreview = -1  ' GuiOpcode: 49 Offset Dec: 321260
     MaxButton = -1  ' GuiOpcode: 38 Offset Dec: 321262
     MinButton = -1  ' GuiOpcode: 39 Offset Dec: 321264
     ControlBox = -1  ' GuiOpcode: 40 Offset Dec: 321266
     MDIChild = -1  ' GuiOpcode: 48 Offset Dec: 321268
     ClipControls = -1  ' GuiOpcode: 50 Offset Dec: 321270
     ClientLeft = 12
     ClientTop = 12
     ClientWidth = 13260
     ClientHeight = 9384
          BeginProperty Font
               Name = "Trebuchet MS"
               Size = 9.6
               Charset = 0
               Weight = 400
               Italic = 0
               Underline = 0
               Strikethrough = 0
          EndProperty
     Appearance = 0  ' GuiOpcode: 65 Offset Dec: 321313
     'Object Offset: 321316
     Begin VB.PictureBox Picture2
          BackColor = -2147483643  ' GuiOpcode: 1 Offset Dec: 321334
          ForeColor = -2147483640  ' GuiOpcode: 4 Offset Dec: 321339
          Left = -120
          Top = 8760
          Height = 615
          Width = 14295
          TabIndex = 25  ' GuiOpcode: 18 Offset Dec: 321353
          ScaleMode = 1  ' GuiOpcode: 26 Offset Dec: 321356
          Appearance = 0  ' GuiOpcode: 59 Offset Dec: 321361
          'Object Offset: 321364
          Begin VB.TextBox TxtSearch
               Left = 1680
               Top = 120
               Height = 360
               Width = 3255
               TabIndex = 26  ' GuiOpcode: 18 Offset Dec: 321392
                    BeginProperty Font
                         Name = "Tahoma"
                         Size = 9.6
                         Charset = 0
                         Weight = 400
                         Italic = 0
                         Underline = 0
                         Strikethrough = 0
                    EndProperty
               Appearance = 0  ' GuiOpcode: 48 Offset Dec: 321413
          End
          'Object Offset: 321416
          Begin VB.Label Label1
               Caption = "Search Text"  ' GuiOpcode: 1 Offset Dec: 321432
               Left = 360
               Top = 165
               Height = 255
               Width = 1095
               TabIndex = 27  ' GuiOpcode: 18 Offset Dec: 321456
               BackStyle = 0  ' GuiOpcode: 31 Offset Dec: 321459
                    BeginProperty Font
                         Name = "Tahoma"
                         Size = 9
                         Charset = 0
                         Weight = 700
                         Italic = 0
                         Underline = 0
                         Strikethrough = 0
                    EndProperty
          End
     End
     'Object Offset: 321481
     Begin VB.CommandButton CmdRefresh
          Caption = "&Refresh"  ' GuiOpcode: 1 Offset Dec: 321501
          BackColor = 16777215  ' GuiOpcode: 3 Offset Dec: 321513
          Left = 1920
          Top = 2400
          Height = 495
          Width = 1575
          Visible = -1  ' GuiOpcode: 9 Offset Dec: 321527
          TabIndex = 24  ' GuiOpcode: 17 Offset Dec: 321529
          Appearance = 0  ' GuiOpcode: 31 Offset Dec: 321532
          Style = 1  ' GuiOpcode: 41 Offset Dec: 321534
     End
     'Object Offset: 321537
     Begin VB.PictureBox Picture3
          BackColor = 8780529  ' GuiOpcode: 1 Offset Dec: 321555
          ForeColor = -2147483640  ' GuiOpcode: 4 Offset Dec: 321560
          Left = 120
          Top = 720
          Height = 1575
          Width = 12975
          TabIndex = 4  ' GuiOpcode: 18 Offset Dec: 321574
          ScaleMode = 1  ' GuiOpcode: 26 Offset Dec: 321577
          Appearance = 0  ' GuiOpcode: 59 Offset Dec: 321582
          'Object Offset: 321585
          Begin VB.TextBox txtpresentDays
               Left = 1695
               Top = 1080
               Height = 390
               Width = 735
               TabIndex = 20  ' GuiOpcode: 18 Offset Dec: 321618
               Alignment = 1  ' GuiOpcode: 36 Offset Dec: 321621
               Appearance = 0  ' GuiOpcode: 48 Offset Dec: 321623
          End
          'Object Offset: 321626
          Begin VB.Combobox dbcMonth
               Style = 2  ' GuiOpcode: 1 Offset Dec: 321644
               Left = 1695
               Top = 120
               Height = 390
               Width = 795
               Text = ""  ' GuiOpcode: 12 Offset Dec: 321655
               List = "JanFebMarApr"  ' GuiOpcode: 22 Offset Dec: 321659
               BackColor = 1853180416  ' GuiOpcode: 3 Offset Dec: 321689
               BackColor = 1819625984  ' GuiOpcode: 3 Offset Dec: 321694
               BackColor = 1735737600  ' GuiOpcode: 3 Offset Dec: 321699
               BackColor = 1885688576  ' GuiOpcode: 3 Offset Dec: 321704
               BackColor = 1952665344  ' GuiOpcode: 3 Offset Dec: 321709
               BackColor = 1987005952  ' GuiOpcode: 3 Offset Dec: 321714
               BackColor = 1667580928  ' GuiOpcode: 3 Offset Dec: 321719
               ItemData = 196620  ' GuiOpcode: 33 Offset Dec: 321724
               Style = 0  ' GuiOpcode: 1 Offset Dec: 321729
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 321731
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 321734
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 321737
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 321740
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 321743
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 321746
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 321749
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 321752
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 321755
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 321758
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 321761
               OLEDragMode = 294  ' GuiOpcode: 48 Offset Dec: 321764
               Name = "êê_"  ' GuiOpcode: 0 Offset Dec: 321767
               Text = "ebuchet MS+"  ' GuiOpcode: 12 Offset Dec: 321776
          End
          'Object Offset: 321792
          Begin VB.Combobox dbcYr
               Left = 1665
               Top = 600
               Height = 390
               Width = 1095
               Text = "Combo1"  ' GuiOpcode: 12 Offset Dec: 321816
               TabIndex = 18  ' GuiOpcode: 19 Offset Dec: 321826
               List = "199519961997199819992000200120022003200420052"  ' GuiOpcode: 22 Offset Dec: 321829
               OLEDragMode = 1078  ' GuiOpcode: 48 Offset Dec: 321904
               Name = "07"  ' GuiOpcode: 0 Offset Dec: 321907
               Locked = -1  ' GuiOpcode: 50 Offset Dec: 321914
               OLEDragMode = 1080  ' GuiOpcode: 48 Offset Dec: 321916
               Name = "09"  ' GuiOpcode: 0 Offset Dec: 321919
               Locked = -1  ' GuiOpcode: 50 Offset Dec: 321926
               OLEDropMode = 1072  ' GuiOpcode: 49 Offset Dec: 321928
               Name = "11"  ' GuiOpcode: 0 Offset Dec: 321931
               Locked = -1  ' GuiOpcode: 50 Offset Dec: 321938
               OLEDropMode = 1074  ' GuiOpcode: 49 Offset Dec: 321940
               Name = "13"  ' GuiOpcode: 0 Offset Dec: 321943
               Locked = -1  ' GuiOpcode: 50 Offset Dec: 321950
               OLEDropMode = 1076  ' GuiOpcode: 49 Offset Dec: 321952
               Name = "15"  ' GuiOpcode: 0 Offset Dec: 321955
               Locked = -1  ' GuiOpcode: 50 Offset Dec: 321962
               OLEDropMode = 1078  ' GuiOpcode: 49 Offset Dec: 321964
               Name = "17"  ' GuiOpcode: 0 Offset Dec: 321967
               Locked = -1  ' GuiOpcode: 50 Offset Dec: 321974
               OLEDropMode = 1080  ' GuiOpcode: 49 Offset Dec: 321976
               Name = "19"  ' GuiOpcode: 0 Offset Dec: 321979
               Locked = -1  ' GuiOpcode: 50 Offset Dec: 321986
               Locked = -1  ' GuiOpcode: 50 Offset Dec: 321988
               ForeColor = 842019328  ' GuiOpcode: 4 Offset Dec: 321990
               OLEDropMode = 4  ' GuiOpcode: 49 Offset Dec: 321995
               Locked = -1  ' GuiOpcode: 50 Offset Dec: 321998
               Locked = -1  ' GuiOpcode: 50 Offset Dec: 322000
               ForeColor = 842019328  ' GuiOpcode: 4 Offset Dec: 322002
               TopIndex = 4  ' GuiOpcode: 51 Offset Dec: 322007
               Locked = -1  ' GuiOpcode: 50 Offset Dec: 322010
               Locked = -1  ' GuiOpcode: 50 Offset Dec: 322012
               ForeColor = 842019328  ' GuiOpcode: 4 Offset Dec: 322014
               Locked = -1  ' GuiOpcode: 50 Offset Dec: 322036
               ForeColor = 842019328  ' GuiOpcode: 4 Offset Dec: 322038
               ForeColor = 858796544  ' GuiOpcode: 4 Offset Dec: 322044
               OLEDragMode = 9249  ' GuiOpcode: 48 Offset Dec: 322049
               Name = "0"  ' GuiOpcode: 0 Offset Dec: 322052
               Style = 0  ' GuiOpcode: 1 Offset Dec: 322061
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322063
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322066
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322069
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322072
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322075
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322078
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322081
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322084
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322087
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322090
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322093
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322096
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322099
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322102
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322105
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322108
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322111
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322114
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322117
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322120
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322123
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322126
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322129
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322132
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322135
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322138
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322141
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322144
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322147
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322150
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322153
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322156
               OLEDragMode = 1  ' GuiOpcode: 48 Offset Dec: 322159
               OLEDragMode = 294  ' GuiOpcode: 48 Offset Dec: 322162
               Name = "êê_"  ' GuiOpcode: 0 Offset Dec: 322165
               Text = "ebuchet MS+"  ' GuiOpcode: 12 Offset Dec: 322174
          End
          'Object Offset: 322190
          Begin VB.Checkbox chkShift
               Caption = "&Shift"  ' GuiOpcode: 1 Offset Dec: 322208
               BackColor = 8780529  ' GuiOpcode: 3 Offset Dec: 322218
               ForeColor = -2147483640  ' GuiOpcode: 4 Offset Dec: 322223
               Left = 3240
               Top = 1080
               Height = 270
               Width = 855
               TabIndex = 14  ' GuiOpcode: 18 Offset Dec: 322237
                    BeginProperty Font
                         Name = "Trebuchet MS"
                         Size = 9.6
                         Charset = 0
                         Weight = 700
                         Italic = 0
                         Underline = 0
                         Strikethrough = 0
                    EndProperty
               Appearance = -256  ' GuiOpcode: 34 Offset Dec: 322264
          End
          'Object Offset: 413137

'Generated by Semi VB Decompiler -vbgamer45
Sub NullValueCheck()
End Sub
Sub OpenRsAdd()
End Sub
Sub MMddYY()
End Sub
Sub FindValue()
End Sub
Sub FindValuenTfatSet()
End Sub
