VERSION 5.00
'Object Offset: 457205
Begin VB.Form FrmAttendanceNew
     BackColor = 12648447  ' GuiOpcode: 3 Offset Dec: 317475
     ScaleMode = 1  ' GuiOpcode: 25 Offset Dec: 317480
     WhatsThisButton = -1  ' GuiOpcode: 66 Offset Dec: 317483
     BorderStyle = 1  ' GuiOpcode: 34 Offset Dec: 317485
     LinkTopic = "Form1"  ' GuiOpcode: 36 Offset Dec: 317492
     MaxButton = -1  ' GuiOpcode: 38 Offset Dec: 317501
     MinButton = -1  ' GuiOpcode: 39 Offset Dec: 317503
     ControlBox = -1  ' GuiOpcode: 40 Offset Dec: 317505
     MDIChild = -1  ' GuiOpcode: 48 Offset Dec: 317507
     ClientLeft = 12
     ClientTop = 12
     ClientWidth = 7740
     ClientHeight = 3600
          BeginProperty Font
               Name = "Trebuchet MS"
               Size = 9
               Charset = 0
               Weight = 400
               Italic = 0
               Underline = 0
               Strikethrough = 0
          EndProperty
     Appearance = 0  ' GuiOpcode: 65 Offset Dec: 317550
     'Object Offset: 317553
     Begin VB.TextBox TxtYear
          Left = 3360
          Top = 1920
          Height = 390
          Width = 1215
          TabIndex = 16  ' GuiOpcode: 18 Offset Dec: 317579
          Appearance = 0  ' GuiOpcode: 48 Offset Dec: 317582
     End
     'Object Offset: 317585
     Begin VB.TextBox TxtMonth
          Left = 1440
          Top = 1920
          Height = 390
          Width = 735
          TabIndex = 15  ' GuiOpcode: 18 Offset Dec: 317612
          Appearance = 0  ' GuiOpcode: 48 Offset Dec: 317615
     End
     'Object Offset: 317618
     Begin VB.PictureBox Picture1
          BackColor = 8780529  ' GuiOpcode: 1 Offset Dec: 317636
          ForeColor = -2147483640  ' GuiOpcode: 4 Offset Dec: 317641
          Left = -240
          Top = 0
          Height = 560
          Width = 9015
          TabIndex = 9  ' GuiOpcode: 18 Offset Dec: 317655
          ScaleMode = 1  ' GuiOpcode: 26 Offset Dec: 317658
          FillColor = 16637092  ' GuiOpcode: 31 Offset Dec: 317663
          Appearance = 0  ' GuiOpcode: 59 Offset Dec: 317668
          'Object Offset: 317671
          Begin XButtons.XButton cmdClose 'Length:2280
          End
          'Object Offset: 319952
          Begin VB.Label Label8
               Caption = "Attendance Update"  ' GuiOpcode: 1 Offset Dec: 319968
               ForeColor = -2147483640  ' GuiOpcode: 4 Offset Dec: 319989
               Left = 360
               Top = 105
               Height = 255
               Width = 4215
               TabIndex = 11  ' GuiOpcode: 18 Offset Dec: 320003
               BackStyle = 0  ' GuiOpcode: 31 Offset Dec: 320006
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
     'Object Offset: 320034
     Begin VB.TextBox Txtserver
          Left = 1440
          Top = 720
          Height = 390
          Width = 1815
          Enabled = -1  ' GuiOpcode: 8 Offset Dec: 320062
          TabIndex = 4  ' GuiOpcode: 18 Offset Dec: 320064
          Locked = -1  ' GuiOpcode: 45 Offset Dec: 320067
               BeginProperty Font
                    Name = "Trebuchet MS"
                    Size = 9.6
                    Charset = 0
                    Weight = 400
                    Italic = 0
                    Underline = 0
                    Strikethrough = 0
               EndProperty
          Appearance = 0  ' GuiOpcode: 48 Offset Dec: 320093
     End
     'Object Offset: 320096
     Begin VB.TextBox TxtDatabase
          Left = 1440
          Top = 1200
          Height = 390
          Width = 1815
          Enabled = -1  ' GuiOpcode: 8 Offset Dec: 320126
          TabIndex = 3  ' GuiOpcode: 18 Offset Dec: 320128
          Locked = -1  ' GuiOpcode: 45 Offset Dec: 320131
               BeginProperty Font
                    Name = "Trebuchet MS"
                    Size = 9.6
                    Charset = 0
                    Weight = 400
                    Italic = 0
                    Underline = 0
                    Strikethrough = 0
               EndProperty
          Appearance = 0  ' GuiOpcode: 48 Offset Dec: 320157
     End
     'Object Offset: 320160
     Begin VB.TextBox TxtTargetServer
          Left = 5040
          Top = 720
          Height = 390
          Width = 1935
          Enabled = -1  ' GuiOpcode: 8 Offset Dec: 320194
          Visible = -1  ' GuiOpcode: 9 Offset Dec: 320196
          TabIndex = 2  ' GuiOpcode: 18 Offset Dec: 320198
          Locked = -1  ' GuiOpcode: 45 Offset Dec: 320201
               BeginProperty Font
                    Name = "Trebuchet MS"
                    Size = 9.6
                    Charset = 0
                    Weight = 400
                    Italic = 0
                    Underline = 0
                    Strikethrough = 0
               EndProperty
          Appearance = 0  ' GuiOpcode: 48 Offset Dec: 320227
     End
     'Object Offset: 320230
     Begin VB.TextBox TxtTargetDatabase
          Left = 5040
          Top = 1200
          Height = 390
          Width = 1935
          Enabled = -1  ' GuiOpcode: 8 Offset Dec: 320266
          Visible = -1  ' GuiOpcode: 9 Offset Dec: 320268
          TabIndex = 1  ' GuiOpcode: 18 Offset Dec: 320270
          Locked = -1  ' GuiOpcode: 45 Offset Dec: 320273
               BeginProperty Font
                    Name = "Trebuchet MS"
                    Size = 9.6
                    Charset = 0
                    Weight = 400
                    Italic = 0
                    Underline = 0
                    Strikethrough = 0
               EndProperty
          Appearance = 0  ' GuiOpcode: 48 Offset Dec: 320299
     End
     'Object Offset: 320302
     Begin VB.CommandButton CmdUpdate
          Caption = "&Update Data"  ' GuiOpcode: 1 Offset Dec: 320321
          BackColor = 16777215  ' GuiOpcode: 3 Offset Dec: 320337
          Left = 5880
          Top = 2640
          Height = 495
          Width = 1575
          TabIndex = 0  ' GuiOpcode: 17 Offset Dec: 320351
               BeginProperty Font
                    Name = "Trebuchet MS"
                    Size = 9.6
                    Charset = 0
                    Weight = 700
                    Italic = 0
                    Underline = 0
                    Strikethrough = 0
               EndProperty
          Appearance = 0  ' GuiOpcode: 31 Offset Dec: 320378
          Style = 1  ' GuiOpcode: 41 Offset Dec: 320380
     End
     'Object Offset: 320383
     Begin VB.PictureBox 
     End
     'Object Offset: 386897

'Generated by Semi VB Decompiler -vbgamer45
Sub OpenRsAdd()
End Sub
Sub OpenRsView()
End Sub
Sub NullValueCheck()
End Sub
Sub FindValue()
End Sub
