VERSION 5.00
'Object Offset: 457205
Begin VB.Form FrmMachineUpdate
     Caption = "Shift Rotation"  ' GuiOpcode: 1 Offset Dec: 288727
     BackColor = 12648447  ' GuiOpcode: 3 Offset Dec: 288745
     ScaleMode = 1  ' GuiOpcode: 25 Offset Dec: 288750
     WhatsThisButton = -1  ' GuiOpcode: 66 Offset Dec: 288753
     LinkTopic = "Form1"  ' GuiOpcode: 36 Offset Dec: 288760
     MaxButton = -1  ' GuiOpcode: 38 Offset Dec: 288769
     ClientLeft = 120
     ClientTop = 456
     ClientWidth = 8988
     ClientHeight = 7584
          BeginProperty Font
               Name = "Trebuchet MS"
               Size = 9.6
               Charset = 0
               Weight = 400
               Italic = 0
               Underline = 0
               Strikethrough = 0
          EndProperty
     Appearance = 0  ' GuiOpcode: 65 Offset Dec: 288812
     'Object Offset: 288815
     Begin VB.PictureBox Picture1
          BackColor = 8780529  ' GuiOpcode: 1 Offset Dec: 288833
          Left = 0
          Top = 0
          Height = 1935
          Width = 9975
          TabIndex = 1  ' GuiOpcode: 18 Offset Dec: 288847
          ScaleMode = 1  ' GuiOpcode: 26 Offset Dec: 288850
          ClipControls = -1  ' GuiOpcode: 48 Offset Dec: 288855
          'Object Offset: 288858
          Begin VB.TextBox txtIp1
               Left = 3240
               Top = 120
               Height = 390
               Width = 1455
               Text = "192.168.1.201"  ' GuiOpcode: 11 Offset Dec: 288883
               TabIndex = 16  ' GuiOpcode: 18 Offset Dec: 288900
               Appearance = 0  ' GuiOpcode: 48 Offset Dec: 288903
          End
          'Object Offset: 288906
          Begin VB.CommandButton Command3
               Caption = "Transfer In Excel"  ' GuiOpcode: 1 Offset Dec: 288924
               BackColor = 16777215  ' GuiOpcode: 3 Offset Dec: 288945
               Left = 7080
               Top = 600
               Height = 495
               Width = 1695
               Visible = -1  ' GuiOpcode: 9 Offset Dec: 288959
               TabIndex = 15  ' GuiOpcode: 17 Offset Dec: 288961
               Appearance = 0  ' GuiOpcode: 31 Offset Dec: 288964
               Style = 1  ' GuiOpcode: 41 Offset Dec: 288966
          End
          'Object Offset: 288969
          Begin MSComCtl2.DTPicker mToDate 'Length:189
          End
          'Object Offset: 289159
          Begin VB.CommandButton Command1
               Caption = "&Get Attn Log From Machine "  ' GuiOpcode: 1 Offset Dec: 289177
               BackColor = 16777215  ' GuiOpcode: 3 Offset Dec: 289208
               Left = 4080
               Top = 120
               Height = 615
               Width = 2535
               Visible = -1  ' GuiOpcode: 9 Offset Dec: 289222
               TabIndex = 9  ' GuiOpcode: 17 Offset Dec: 289224
                    BeginProperty Font
                         Name = "Trebuchet MS"
                         Size = 9.6
                         Charset = 0
                         Weight = 700
                         Italic = 0
                         Underline = 0
                         Strikethrough = 0
                    EndProperty
               Appearance = 0  ' GuiOpcode: 31 Offset Dec: 289251
               Style = 1  ' GuiOpcode: 41 Offset Dec: 289253
          End
          'Object Offset: 289256
          Begin VB.CommandButton CmdUpdate
               Caption = "&Update in Tfat"  ' GuiOpcode: 1 Offset Dec: 289275
               BackColor = 16777215  ' GuiOpcode: 3 Offset Dec: 289294
               Left = 7080
               Top = 1200
               Height = 495
               Width = 1695
               Visible = -1  ' GuiOpcode: 9 Offset Dec: 289308
               TabIndex = 8  ' GuiOpcode: 17 Offset Dec: 289310
                    BeginProperty Font
                         Name = "Trebuchet MS"
                         Size = 9.6
                         Charset = 0
                         Weight = 700
                         Italic = 0
                         Underline = 0
                         Strikethrough = 0
                    EndProperty
               Appearance = 0  ' GuiOpcode: 31 Offset Dec: 289337
               Style = 1  ' GuiOpcode: 41 Offset Dec: 289339
          End
          'Object Offset: 289342
          Begin VB.TextBox txtIp
               Left = 960
               Top = 120
               Height = 390
               Width = 1455
               Text = "192.168.1.201"  ' GuiOpcode: 11 Offset Dec: 289366
               TabIndex = 5  ' GuiOpcode: 18 Offset Dec: 289383
               Appearance = 0  ' GuiOpcode: 48 Offset Dec: 289386
          End
          'Object Offset: 289389
          Begin VB.TextBox TxtPort
               Left = 960
               Top = 600
               Height = 390
               Width = 1095
               Text = "4370"  ' GuiOpcode: 11 Offset Dec: 289415
               TabIndex = 4  ' GuiOpcode: 18 Offset Dec: 289423
               Appearance = 0  ' GuiOpcode: 48 Offset Dec: 289426
          End
          'Object Offset: 289429
          Begin VB.CommandButton CmdConnect
               Caption = "&Shift Rotation"  ' GuiOpcode: 1 Offset Dec: 289449
               BackColor = 16777215  ' GuiOpcode: 3 Offset Dec: 289468
               Left = 2040
               Top = 1200
               Height = 495
               Width = 1695
               TabIndex = 3  ' GuiOpcode: 17 Offset Dec: 289482
                    BeginProperty Font
                         Name = "Trebuchet MS"
                         Size = 9.6
                         Charset = 0
                         Weight = 700
                         Italic = 0
                         Underline = 0
                         Strikethrough = 0
                    EndProperty
               Appearance = 0  ' GuiOpcode: 31 Offset Dec: 289509
               Style = 1  ' GuiOpcode: 41 Offset Dec: 289511
          End
          'Object Offset: 289514
          Begin VB.CommandButton Command2
               Caption = "Emp. Update"  ' GuiOpcode: 1 Offset Dec: 289532
               BackColor = 16777215  ' GuiOpcode: 3 Offset Dec: 289547
               Left = 240
               Top = 1200
               Height = 495
               Width = 1695
               TabIndex = 2  ' GuiOpcode: 17 Offset Dec: 289561
                    BeginProperty Font
                         Name = "Trebuchet MS"
                         Size = 9.6
                         Charset = 0
                         Weight = 700
                         Italic = 0
                         Underline = 0
                         Strikethrough = 0
                    EndProperty
               Appearance = 0  ' GuiOpcode: 31 Offset Dec: 289588
               Style = 1  ' GuiOpcode: 41 Offset Dec: 289590
          End
          'Object Offset: 289593
          Begin MSComCtl2.DTPicker mFromDate 'Length:191
          End
          'Object Offset: 289785
          Begin VB.Label Label5
               Caption = "IP 2"  ' GuiOpcode: 1 Offset Dec: 289801
               Left = 2640
               Top = 120
               Height = 375
               Width = 375
               TabIndex = 17  ' GuiOpcode: 18 Offset Dec: 289818
               BackStyle = 0  ' GuiOpcode: 31 Offset Dec: 289821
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
          'Object Offset: 289848
          Begin VB.Label Label4
               Caption = "To Date"  ' GuiOpcode: 1 Offset Dec: 289864
               Left = 4080
               Top = 1320
               Height = 375
               Width = 975
               Visible = -1  ' GuiOpcode: 10 Offset Dec: 289884
               TabIndex = 14  ' GuiOpcode: 18 Offset Dec: 289886
               BackStyle = 0  ' GuiOpcode: 31 Offset Dec: 289889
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
          'Object Offset: 289916
          Begin VB.Label Label3
               Caption = "From Date"  ' GuiOpcode: 1 Offset Dec: 289932
               Left = 4080
               Top = 840
               Height = 375
               Width = 975
               Visible = -1  ' GuiOpcode: 10 Offset Dec: 289954
               TabIndex = 13  ' GuiOpcode: 18 Offset Dec: 289956
               BackStyle = 0  ' GuiOpcode: 31 Offset Dec: 289959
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
          'Object Offset: 289986
          Begin VB.Label Label1
               Caption = "IP"  ' GuiOpcode: 1 Offset Dec: 290002
               Left = 240
               Top = 120
               Height = 375
               Width = 375
               TabIndex = 7  ' GuiOpcode: 18 Offset Dec: 290017
               BackStyle = 0  ' GuiOpcode: 31 Offset Dec: 290020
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
          'Object Offset: 290047
          Begin VB.Label Label2
               Caption = "Port"  ' GuiOpcode: 1 Offset Dec: 290063
               Left = 240
               Top = 600
               Height = 375
               Width = 375
               TabIndex = 6  ' GuiOpcode: 18 Offset Dec: 290080
               BackStyle = 0  ' GuiOpcode: 31 Offset Dec: 290083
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
     'Object Offset: 290111
     Begin VB.Timer Timer1
          Interval = 100  ' GuiOpcode: 3 Offset Dec: 290127
          Left=10200
          Top=-240
     End
     'Object Offset: 290143
     Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 'Length:408
     End
     'Object Offset: 290552
     Begin VB.Label lblTZ
          Caption = "Label3"  ' GuiOpcode: 1 Offset Dec: 290567
          Left = 1440
          Top = -1200
          Height = 615
          Width = 1695
          Visible = -1  ' GuiOpcode: 10 Offset Dec: 290586
          TabIndex = 0  ' GuiOpcode: 18 Offset Dec: 290588
     End
End
'Object Offset: 286973

'Generated by Semi VB Decompiler -vbgamer45
Sub FindValue()
End Sub
Sub FindValue1()
End Sub
Sub NullValueCheck()
End Sub
Sub OpenRsAdd()
End Sub
