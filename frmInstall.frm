VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmInstall 
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   7590
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   11970
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7590
   ScaleWidth      =   11970
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraSunDtl 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   5775
      Left            =   120
      TabIndex        =   126
      Top             =   960
      Visible         =   0   'False
      Width           =   11565
      Begin VB.CommandButton cmdinvoice_sun 
         Caption         =   "...."
         Height          =   285
         Left            =   6840
         TabIndex        =   241
         Top             =   2400
         Width           =   255
      End
      Begin VB.TextBox InvSunDt 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5160
         MaxLength       =   50
         TabIndex        =   240
         Tag             =   "Despatched On"
         Top             =   2400
         Width           =   1680
      End
      Begin VB.ComboBox drp_chd3 
         Height          =   315
         ItemData        =   "frmInstall.frx":0000
         Left            =   7920
         List            =   "frmInstall.frx":000A
         Style           =   2  'Dropdown List
         TabIndex        =   235
         Top             =   2400
         Width           =   1095
      End
      Begin VB.TextBox dtEDD2 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   227
         Tag             =   "Warranty Start Date"
         ToolTipText     =   "Maximum Length 50"
         Top             =   2400
         Width           =   1680
      End
      Begin VB.CommandButton cmdEDD2 
         Caption         =   "...."
         Height          =   285
         Left            =   3480
         TabIndex        =   226
         Top             =   2400
         Width           =   255
      End
      Begin VB.ComboBox txtSunInsType 
         Appearance      =   0  'Flat
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   219
         Tag             =   "Installation Type"
         Top             =   1700
         Width           =   1935
      End
      Begin VB.ComboBox txtProductCat 
         Appearance      =   0  'Flat
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   8880
         Style           =   2  'Dropdown List
         TabIndex        =   218
         Tag             =   "Product Category"
         Top             =   120
         Width           =   1935
      End
      Begin MSComCtl2.MonthView mnvSun 
         Height          =   2370
         Left            =   3120
         TabIndex        =   165
         Top             =   0
         Visible         =   0   'False
         Width           =   2910
         _ExtentX        =   5133
         _ExtentY        =   4180
         _Version        =   393216
         ForeColor       =   -2147483630
         BackColor       =   -2147483633
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         StartOfWeek     =   73990145
         CurrentDate     =   37605
      End
      Begin VB.ComboBox cbo_backln2 
         Height          =   315
         ItemData        =   "frmInstall.frx":0017
         Left            =   9960
         List            =   "frmInstall.frx":0021
         TabIndex        =   215
         Top             =   2040
         Width           =   1095
      End
      Begin VB.TextBox txt_SPEDt2 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   8880
         MaxLength       =   50
         TabIndex        =   214
         Tag             =   "Warranty Start Date"
         ToolTipText     =   "Maximum Length 50"
         Top             =   2760
         Visible         =   0   'False
         Width           =   1680
      End
      Begin VB.CommandButton cmdSPEDt2 
         Caption         =   "...."
         Height          =   285
         Left            =   10560
         TabIndex        =   213
         Top             =   2760
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.TextBox txt_oemvendor2 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2520
         MaxLength       =   50
         TabIndex        =   212
         Top             =   2760
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.TextBox txtphone 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5160
         MaxLength       =   100
         TabIndex        =   190
         Tag             =   "Approximate AMC Value"
         ToolTipText     =   "Maximum Length 50"
         Top             =   2040
         Width           =   1920
      End
      Begin VB.TextBox txtper 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1800
         MaxLength       =   200
         TabIndex        =   189
         Tag             =   "Installation Address"
         Top             =   2040
         Width           =   2175
      End
      Begin VB.OptionButton Option6 
         Caption         =   "ESD"
         Height          =   195
         Left            =   8040
         TabIndex        =   188
         Top             =   2040
         Width           =   735
      End
      Begin VB.OptionButton Option5 
         Caption         =   "GSD"
         Height          =   195
         Left            =   7200
         TabIndex        =   187
         Top             =   2040
         Width           =   735
      End
      Begin VB.ComboBox cboSunReg 
         Height          =   315
         Left            =   9720
         TabIndex        =   181
         Top             =   3240
         Width           =   855
      End
      Begin VB.TextBox txtSunServicePack 
         Appearance      =   0  'Flat
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   6000
         MaxLength       =   35
         TabIndex        =   174
         Tag             =   "M/C Number"
         Top             =   2760
         Width           =   1455
      End
      Begin VB.TextBox txtSunReason 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5160
         MaxLength       =   100
         TabIndex        =   172
         Top             =   1710
         Width           =   1920
      End
      Begin VB.TextBox txtSunQty 
         Appearance      =   0  'Flat
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   10680
         Locked          =   -1  'True
         TabIndex        =   169
         Tag             =   "Quantity"
         Top             =   1680
         Width           =   375
      End
      Begin VB.TextBox txtSunLocal 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7560
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   168
         Tag             =   "Sales Price"
         ToolTipText     =   "Maximum Length 50"
         Top             =   1680
         Width           =   495
      End
      Begin VB.CommandButton cmdSunWarr 
         Caption         =   "...."
         Height          =   285
         Left            =   3480
         TabIndex        =   164
         Top             =   1395
         Width           =   255
      End
      Begin VB.CommandButton cmdSunDespatch 
         Caption         =   "...."
         Height          =   285
         Left            =   3480
         TabIndex        =   163
         Top             =   1095
         Width           =   255
      End
      Begin VB.PictureBox pctOuter 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   1620
         Left            =   240
         ScaleHeight     =   1590
         ScaleWidth      =   10755
         TabIndex        =   156
         Top             =   3600
         Width           =   10785
         Begin VB.VScrollBar VScrollBilling 
            Height          =   270
            Left            =   10440
            TabIndex        =   160
            Top             =   0
            Width           =   255
         End
         Begin VB.PictureBox pctInner 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   285
            Left            =   -120
            ScaleHeight     =   285
            ScaleWidth      =   10455
            TabIndex        =   157
            Top             =   0
            Width           =   10455
            Begin VB.TextBox txtSunSrNo 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Index           =   0
               Left            =   120
               Locked          =   -1  'True
               MaxLength       =   40
               TabIndex        =   141
               TabStop         =   0   'False
               Top             =   0
               Width           =   495
            End
            Begin VB.TextBox txtServType 
               Appearance      =   0  'Flat
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Index           =   0
               Left            =   6700
               MaxLength       =   40
               TabIndex        =   145
               Tag             =   "Item Code"
               Top             =   0
               Width           =   1455
            End
            Begin VB.TextBox txtWarrStDtlDate 
               Appearance      =   0  'Flat
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Index           =   0
               Left            =   600
               Locked          =   -1  'True
               MaxLength       =   40
               TabIndex        =   142
               Tag             =   "Description"
               ToolTipText     =   "Maximum Length 40"
               Top             =   0
               Width           =   2260
            End
            Begin VB.TextBox txtNoOfMonths 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Index           =   0
               Left            =   2850
               MaxLength       =   40
               TabIndex        =   143
               Tag             =   "Quantity"
               Top             =   0
               Width           =   1695
            End
            Begin VB.TextBox txtWarrEndDate 
               Appearance      =   0  'Flat
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Index           =   0
               Left            =   4530
               Locked          =   -1  'True
               MaxLength       =   40
               TabIndex        =   144
               Tag             =   "Quantity"
               Top             =   0
               Width           =   2175
            End
            Begin VB.Image imgHelpSevType 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Index           =   0
               Left            =   8160
               Stretch         =   -1  'True
               Top             =   0
               Width           =   285
            End
            Begin VB.Label lblAdd 
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               Caption         =   "+"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00008000&
               Height          =   240
               Index           =   0
               Left            =   8520
               TabIndex        =   159
               ToolTipText     =   "Click Here To Add An Item"
               Top             =   0
               Width           =   195
               WordWrap        =   -1  'True
            End
            Begin VB.Label lblDelete 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               Caption         =   "X"
               BeginProperty Font 
                  Name            =   "Verdana"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000FF&
               Height          =   285
               Index           =   0
               Left            =   8760
               TabIndex        =   158
               ToolTipText     =   "Click Here To Remove The Item"
               Top             =   0
               Width           =   135
            End
         End
      End
      Begin VB.CommandButton cmdSunDtlCancel 
         Appearance      =   0  'Flat
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   300
         Left            =   10080
         Style           =   1  'Graphical
         TabIndex        =   147
         Top             =   5280
         Width           =   1005
      End
      Begin VB.TextBox txtProdModel 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   8880
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   131
         Tag             =   "Model"
         ToolTipText     =   "Maximum Length 50"
         Top             =   460
         Width           =   1680
      End
      Begin VB.TextBox txtProdMake 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5160
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   130
         Tag             =   "Make"
         ToolTipText     =   "Maximum Length 50"
         Top             =   460
         Width           =   2160
      End
      Begin VB.TextBox txtProdType 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1800
         Locked          =   -1  'True
         MaxLength       =   50
         TabIndex        =   129
         Tag             =   "Product Type"
         ToolTipText     =   "Maximum Length 50"
         Top             =   460
         Width           =   1680
      End
      Begin VB.TextBox txtInsArea 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   127
         Tag             =   "Installation Area"
         ToolTipText     =   "Maximum Length 50"
         Top             =   150
         Width           =   1680
      End
      Begin VB.TextBox txtInsAdd 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5160
         MaxLength       =   254
         TabIndex        =   128
         Tag             =   "Installation Address"
         Top             =   150
         Width           =   2175
      End
      Begin VB.CommandButton cmdSunDtlOk 
         Caption         =   "Ok"
         Height          =   300
         Left            =   9000
         Style           =   1  'Graphical
         TabIndex        =   146
         Top             =   5280
         Width           =   1005
      End
      Begin VB.TextBox txtSunSalePrice 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5160
         MaxLength       =   50
         TabIndex        =   133
         Tag             =   "Sales Price"
         ToolTipText     =   "Maximum Length 50"
         Top             =   780
         Width           =   2175
      End
      Begin VB.TextBox txtSunInvNo 
         Appearance      =   0  'Flat
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   8880
         TabIndex        =   134
         Tag             =   "Invoice No"
         Top             =   760
         Width           =   1935
      End
      Begin VB.TextBox txtSunDespOn 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   135
         Tag             =   "Despatched On"
         Top             =   1095
         Width           =   1680
      End
      Begin VB.TextBox txtSunDespLoc 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5160
         MaxLength       =   50
         TabIndex        =   136
         Tag             =   "Despatched Location"
         ToolTipText     =   "Maximum Length 50"
         Top             =   1095
         Width           =   1680
      End
      Begin VB.TextBox txtSunWarrStDate 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   138
         Tag             =   "Warranty Start Date"
         Top             =   1395
         Width           =   1680
      End
      Begin VB.TextBox txtSunWarrantyEndDate 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   8880
         MaxLength       =   50
         TabIndex        =   140
         Tag             =   "Warranty End Date"
         ToolTipText     =   "Maximum Length 50"
         Top             =   1395
         Width           =   2160
      End
      Begin VB.TextBox txtSunMonths 
         Appearance      =   0  'Flat
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   5160
         MaxLength       =   2
         TabIndex        =   139
         Tag             =   "No Of Months"
         Top             =   1395
         Width           =   1935
      End
      Begin VB.TextBox txtSunConfig 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1800
         MaxLength       =   500
         TabIndex        =   132
         Tag             =   "Configuration"
         ToolTipText     =   "Maximum Length 50"
         Top             =   780
         Width           =   1920
      End
      Begin VB.TextBox txtSunMcNo 
         Appearance      =   0  'Flat
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   8880
         TabIndex        =   137
         Tag             =   "M/C Number"
         Top             =   1095
         Width           =   2175
      End
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         Caption         =   "CHD"
         Height          =   195
         Left            =   7320
         TabIndex        =   234
         Top             =   2400
         Width           =   390
      End
      Begin VB.Label Label10 
         BackStyle       =   0  'Transparent
         Caption         =   "Exp.Dt.Delivery                                    Invoce Date"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   360
         TabIndex        =   228
         Top             =   2400
         Width           =   4815
      End
      Begin VB.Image imgHelpOemMake2 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   3840
         Stretch         =   -1  'True
         Top             =   2760
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.Label Label18 
         Caption         =   "Backline"
         Height          =   255
         Index           =   6
         Left            =   9120
         TabIndex        =   217
         Top             =   2040
         Width           =   855
      End
      Begin VB.Label Label18 
         Caption         =   "OEM/Vendor                            OEM/Vendor Ref No.                          Ser.Pack Enddt       "
         Height          =   255
         Index           =   5
         Left            =   1440
         TabIndex        =   216
         Top             =   2760
         Visible         =   0   'False
         Width           =   9375
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Contact Person                                          Phone No"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   191
         Top             =   2040
         Width           =   4635
      End
      Begin VB.Image imgHelpSunModel 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   10560
         Stretch         =   -1  'True
         Top             =   460
         Width           =   255
      End
      Begin VB.Image imgHelpSunType 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   3480
         Stretch         =   -1  'True
         Top             =   465
         Width           =   255
      End
      Begin VB.Label lblReq 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000004&
         Caption         =   "Warranty Start Date     NO Of Months        Warranty End Date  Service Type    Reg.With SUN"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   195
         Index           =   1
         Left            =   870
         TabIndex        =   161
         Top             =   3360
         Width           =   8835
      End
      Begin VB.Label Label77 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   $"frmInstall.frx":002E
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   155
         Top             =   1755
         Width           =   10275
      End
      Begin VB.Image imgHelpInsArea 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   3480
         Stretch         =   -1  'True
         Top             =   150
         Width           =   255
      End
      Begin VB.Label Label75 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Inst. Address                                            Product Cat  "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3840
         TabIndex        =   154
         Top             =   195
         Width           =   4905
      End
      Begin VB.Label lblInsArea 
         BackStyle       =   0  'Transparent
         Caption         =   "Inst. Area"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   153
         Top             =   165
         Width           =   975
      End
      Begin VB.Label lblProdModel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   " Config.                                                 Unit Price"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   152
         Top             =   825
         Width           =   4425
      End
      Begin VB.Label lblProdType 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   " Product Type                                        Product Make                                          Product Model    "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   151
         Top             =   510
         Width           =   8700
      End
      Begin VB.Label Label65 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Invoice No "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7560
         TabIndex        =   150
         Top             =   840
         Width           =   975
      End
      Begin VB.Image imgHelpSunDespLoc 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   6840
         Stretch         =   -1  'True
         Top             =   1095
         Width           =   255
      End
      Begin VB.Label Label55 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Warr.St. Date                                        No.of Months                                      Warr. End Date"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   148
         Top             =   1410
         Width           =   8295
      End
      Begin VB.Label lblSunDespLoc 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Despatched On                                      Dispatched Fr.                                      M/C Number"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   149
         Top             =   1095
         Width           =   8175
      End
   End
   Begin VB.Frame fraModify 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   3795
      Left            =   360
      TabIndex        =   99
      Top             =   960
      Visible         =   0   'False
      Width           =   11175
      Begin VB.CommandButton cmdInv 
         Caption         =   "...."
         Height          =   285
         Left            =   6720
         TabIndex        =   237
         Top             =   2400
         Width           =   255
      End
      Begin VB.TextBox dtInvoice 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5040
         MaxLength       =   50
         TabIndex        =   236
         Tag             =   "Despatched On"
         Top             =   2400
         Width           =   1680
      End
      Begin VB.ComboBox drp_chd1 
         Height          =   315
         ItemData        =   "frmInstall.frx":00CE
         Left            =   7680
         List            =   "frmInstall.frx":00D8
         Style           =   2  'Dropdown List
         TabIndex        =   231
         Top             =   2400
         Width           =   1095
      End
      Begin VB.TextBox dtEDD1 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   224
         Tag             =   "Warranty Start Date"
         ToolTipText     =   "Maximum Length 50"
         Top             =   2400
         Width           =   1680
      End
      Begin VB.CommandButton cmddtEDD1 
         Caption         =   "...."
         Height          =   285
         Left            =   3360
         TabIndex        =   223
         Top             =   2400
         Width           =   255
      End
      Begin MSComCtl2.MonthView mnvDtls 
         Height          =   2370
         Left            =   5400
         TabIndex        =   125
         Top             =   120
         Visible         =   0   'False
         Width           =   2910
         _ExtentX        =   5133
         _ExtentY        =   4180
         _Version        =   393216
         ForeColor       =   -2147483630
         BackColor       =   -2147483633
         Appearance      =   1
         StartOfWeek     =   73990145
         CurrentDate     =   37606
      End
      Begin VB.TextBox txt_oemvendor1 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   1920
         MaxLength       =   50
         TabIndex        =   209
         Top             =   2880
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CommandButton cmdSPEDt1 
         Caption         =   "...."
         Height          =   285
         Left            =   9960
         TabIndex        =   208
         Top             =   2880
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.TextBox txt_SPEDt1 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   8280
         MaxLength       =   50
         TabIndex        =   207
         Tag             =   "Warranty Start Date"
         ToolTipText     =   "Maximum Length 50"
         Top             =   2880
         Visible         =   0   'False
         Width           =   1680
      End
      Begin VB.ComboBox cbo_backln1 
         Height          =   315
         ItemData        =   "frmInstall.frx":00E5
         Left            =   7680
         List            =   "frmInstall.frx":00EF
         TabIndex        =   206
         Top             =   2040
         Width           =   1095
      End
      Begin VB.TextBox txtconper 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1680
         MaxLength       =   200
         TabIndex        =   193
         Tag             =   "Installation Address"
         Top             =   2040
         Width           =   2175
      End
      Begin VB.TextBox txtphno 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   4800
         MaxLength       =   100
         TabIndex        =   192
         Tag             =   "Approximate AMC Value"
         ToolTipText     =   "Maximum Length 50"
         Top             =   2040
         Width           =   1920
      End
      Begin VB.OptionButton Option2 
         Caption         =   "ESD"
         Height          =   255
         Left            =   8040
         TabIndex        =   184
         Top             =   1680
         Width           =   735
      End
      Begin VB.OptionButton Option1 
         Caption         =   "GSD"
         Height          =   255
         Left            =   7080
         TabIndex        =   183
         Top             =   1680
         Width           =   735
      End
      Begin VB.TextBox txtServicePack 
         Appearance      =   0  'Flat
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   5400
         MaxLength       =   35
         TabIndex        =   175
         Tag             =   "M/C Number"
         Top             =   2880
         Width           =   1455
      End
      Begin VB.TextBox txtDtlReason 
         Appearance      =   0  'Flat
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   5040
         MaxLength       =   100
         TabIndex        =   173
         Top             =   1710
         Width           =   1935
      End
      Begin VB.TextBox txtMachineNumber 
         Appearance      =   0  'Flat
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   8760
         TabIndex        =   57
         Tag             =   "M/C Number"
         Top             =   1095
         Width           =   2175
      End
      Begin VB.TextBox txtQuantity 
         Appearance      =   0  'Flat
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   10440
         Locked          =   -1  'True
         TabIndex        =   61
         Tag             =   "Quantity"
         Top             =   1395
         Width           =   495
      End
      Begin VB.TextBox txtConfiguration 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1680
         MaxLength       =   500
         TabIndex        =   52
         Tag             =   "Configuration"
         ToolTipText     =   "Maximum Length 50"
         Top             =   780
         Width           =   1920
      End
      Begin VB.CommandButton cmdWarr 
         Caption         =   "...."
         Height          =   285
         Left            =   3360
         TabIndex        =   101
         Top             =   1395
         Width           =   255
      End
      Begin VB.TextBox txtMonths 
         Appearance      =   0  'Flat
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   5040
         MaxLength       =   2
         TabIndex        =   59
         Tag             =   "No Of Months"
         Top             =   1395
         Width           =   1935
      End
      Begin VB.TextBox txtWarrantyEndDt 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   8760
         MaxLength       =   50
         TabIndex        =   60
         Tag             =   "Warranty End Date"
         ToolTipText     =   "Maximum Length 50"
         Top             =   1395
         Width           =   1200
      End
      Begin VB.TextBox txtWarrStDate 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   58
         Tag             =   "Warranty Start Date"
         Top             =   1395
         Width           =   1680
      End
      Begin VB.TextBox txtDespatchedLoc 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5040
         MaxLength       =   50
         TabIndex        =   56
         Tag             =   "Despatched Location"
         ToolTipText     =   "Maximum Length 50"
         Top             =   1095
         Width           =   1680
      End
      Begin VB.TextBox txtDespatchedOn 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   55
         Tag             =   "Despatched On"
         Top             =   1095
         Width           =   1680
      End
      Begin VB.TextBox txtInvoiceNo 
         Appearance      =   0  'Flat
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   8760
         TabIndex        =   54
         Tag             =   "Invoice No"
         Top             =   780
         Width           =   1935
      End
      Begin VB.TextBox txtChangeSalePrice 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5040
         MaxLength       =   50
         TabIndex        =   53
         Tag             =   "Sales Price"
         ToolTipText     =   "Maximum Length 50"
         Top             =   780
         Width           =   2175
      End
      Begin VB.CommandButton cmdChangeOk 
         Caption         =   "Ok"
         Height          =   300
         Left            =   8880
         Style           =   1  'Graphical
         TabIndex        =   63
         Top             =   2070
         Width           =   1005
      End
      Begin VB.TextBox txtInstAddress 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5040
         MaxLength       =   254
         TabIndex        =   47
         Tag             =   "Installation Address"
         Top             =   150
         Width           =   2175
      End
      Begin VB.TextBox txtCstArea 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   46
         Tag             =   "Installation Area"
         ToolTipText     =   "Maximum Length 50"
         Top             =   150
         Width           =   1680
      End
      Begin VB.TextBox txtprdtyp 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   49
         Tag             =   "Product Type"
         ToolTipText     =   "Maximum Length 50"
         Top             =   460
         Width           =   1680
      End
      Begin VB.TextBox txtPrdMak 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5040
         MaxLength       =   50
         TabIndex        =   50
         Tag             =   "Make"
         ToolTipText     =   "Maximum Length 50"
         Top             =   460
         Width           =   1920
      End
      Begin VB.TextBox txtPrdMdl 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   8760
         MaxLength       =   50
         TabIndex        =   51
         Tag             =   "Model"
         ToolTipText     =   "Maximum Length 50"
         Top             =   460
         Width           =   1680
      End
      Begin VB.CommandButton cmdChangeCancel 
         Appearance      =   0  'Flat
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   300
         Left            =   9960
         Style           =   1  'Graphical
         TabIndex        =   64
         Top             =   2070
         Width           =   1005
      End
      Begin VB.ComboBox cboProdDtlCat 
         Appearance      =   0  'Flat
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   8880
         Style           =   2  'Dropdown List
         TabIndex        =   48
         Tag             =   "Product Category"
         Top             =   150
         Width           =   1935
      End
      Begin VB.ComboBox cboInst 
         Appearance      =   0  'Flat
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   62
         Tag             =   "Installation Type"
         Top             =   1695
         Width           =   1935
      End
      Begin VB.CommandButton cmdDespatched 
         Caption         =   "...."
         Height          =   285
         Left            =   3360
         TabIndex        =   100
         Top             =   1095
         Width           =   255
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "CHD"
         Height          =   195
         Left            =   7080
         TabIndex        =   230
         Top             =   2400
         Width           =   390
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "Exp.Dt.Delivery                                     InvoiceDate     "
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   225
         Top             =   2400
         Width           =   4815
      End
      Begin VB.Image imgHelpOemMake1 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   3240
         Stretch         =   -1  'True
         Top             =   2880
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.Label Label18 
         Caption         =   "OEM/Vendor                            OEM/Vendor Ref No.                          Ser.Pack Enddt       "
         Height          =   255
         Index           =   4
         Left            =   840
         TabIndex        =   211
         Top             =   2880
         Visible         =   0   'False
         Width           =   9375
      End
      Begin VB.Label Label18 
         Caption         =   "Backline"
         Height          =   255
         Index           =   1
         Left            =   6840
         TabIndex        =   210
         Top             =   2040
         Width           =   855
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Contact Person                                       Phone No"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   240
         TabIndex        =   194
         Top             =   2040
         Width           =   4455
      End
      Begin VB.Label Label29 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Config.                                                Unit Price"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   360
         TabIndex        =   112
         Top             =   825
         Width           =   4305
      End
      Begin VB.Label Label32 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   $"frmInstall.frx":00FC
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   120
         TabIndex        =   111
         Top             =   1410
         Width           =   10185
      End
      Begin VB.Image imgHelpDespatchedLoc 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   6720
         Stretch         =   -1  'True
         Top             =   1095
         Width           =   255
      End
      Begin VB.Label Label35 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Despatched On                                      Dispatched Fr.                                      M/C Number"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   120
         TabIndex        =   110
         Top             =   1110
         Width           =   8175
      End
      Begin VB.Label Label36 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Invoice No"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7320
         TabIndex        =   109
         Top             =   780
         Width           =   915
      End
      Begin VB.Label Label51 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Product Cat"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7320
         TabIndex        =   108
         Top             =   150
         Width           =   1005
      End
      Begin VB.Label lblModel2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Product Model"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7200
         TabIndex        =   107
         Top             =   510
         Width           =   1200
      End
      Begin VB.Label Label53 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Product Type"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   106
         Top             =   510
         Width           =   1125
      End
      Begin VB.Label Label54 
         BackStyle       =   0  'Transparent
         Caption         =   "Product Make"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3720
         TabIndex        =   105
         Top             =   510
         Width           =   1215
      End
      Begin VB.Label lblCstArea 
         BackStyle       =   0  'Transparent
         Caption         =   "Inst. Area"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   104
         Top             =   165
         Width           =   855
      End
      Begin VB.Label Label57 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Inst. Address"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3720
         TabIndex        =   103
         Top             =   195
         Width           =   1140
      End
      Begin VB.Shape Shape4 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   3210
         Left            =   -120
         Top             =   360
         Width           =   11175
      End
      Begin VB.Image imgHelpInstArea 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   3360
         Stretch         =   -1  'True
         Top             =   120
         Width           =   255
      End
      Begin VB.Image imgHelpProductType 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   3345
         Stretch         =   -1  'True
         Top             =   465
         Width           =   255
      End
      Begin VB.Image imgHelpProductMake 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   6960
         Stretch         =   -1  'True
         Top             =   460
         Width           =   255
      End
      Begin VB.Image imgHelpProductModel 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   10425
         Stretch         =   -1  'True
         Top             =   460
         Width           =   255
      End
      Begin VB.Label Label59 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Inst. Type                                             Pending Reason"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   120
         TabIndex        =   102
         Top             =   1755
         Width           =   4935
      End
   End
   Begin VB.Frame fraInstallation 
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   7380
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12255
      Begin VB.CommandButton cmdCancel 
         Appearance      =   0  'Flat
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   300
         Left            =   10440
         Style           =   1  'Graphical
         TabIndex        =   66
         Top             =   6660
         Width           =   1000
      End
      Begin VB.CommandButton cmdOk 
         Caption         =   "Ok"
         Height          =   300
         Left            =   9240
         Style           =   1  'Graphical
         TabIndex        =   65
         Top             =   6660
         Width           =   1000
      End
      Begin TabDlg.SSTab SSTInst 
         Height          =   6135
         Left            =   240
         TabIndex        =   67
         Top             =   360
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   10821
         _Version        =   393216
         TabHeight       =   520
         TabCaption(0)   =   "Warranty Details"
         TabPicture(0)   =   "frmInstall.frx":0192
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Label6"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "Label1"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "lblArea"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "lblDept"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "Shape2"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "lblCustName"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "Label15"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "Label5"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "Label7"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "imgHelpCustomer"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "lblOrgLoc"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "imgHelpOrgLoc"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "imgHelpSupLOc"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).Control(13)=   "Label39"
         Tab(0).Control(13).Enabled=   0   'False
         Tab(0).Control(14)=   "Label8"
         Tab(0).Control(14).Enabled=   0   'False
         Tab(0).Control(15)=   "Label12"
         Tab(0).Control(15).Enabled=   0   'False
         Tab(0).Control(16)=   "lblSuppLoc"
         Tab(0).Control(16).Enabled=   0   'False
         Tab(0).Control(17)=   "Label17"
         Tab(0).Control(17).Enabled=   0   'False
         Tab(0).Control(18)=   "lstCommon"
         Tab(0).Control(18).Enabled=   0   'False
         Tab(0).Control(19)=   "dtpDate"
         Tab(0).Control(19).Enabled=   0   'False
         Tab(0).Control(20)=   "dtpBranchOeDate"
         Tab(0).Control(20).Enabled=   0   'False
         Tab(0).Control(21)=   "cboPmFrequency"
         Tab(0).Control(21).Enabled=   0   'False
         Tab(0).Control(22)=   "txtSlaRemarks"
         Tab(0).Control(22).Enabled=   0   'False
         Tab(0).Control(23)=   "cboSlaType"
         Tab(0).Control(23).Enabled=   0   'False
         Tab(0).Control(24)=   "txtArea"
         Tab(0).Control(24).Enabled=   0   'False
         Tab(0).Control(25)=   "txtDept"
         Tab(0).Control(25).Enabled=   0   'False
         Tab(0).Control(26)=   "cmdInsert"
         Tab(0).Control(26).Enabled=   0   'False
         Tab(0).Control(27)=   "txtCustomerName"
         Tab(0).Control(27).Enabled=   0   'False
         Tab(0).Control(28)=   "txtOeNo"
         Tab(0).Control(28).Enabled=   0   'False
         Tab(0).Control(29)=   "txtInstno"
         Tab(0).Control(29).Enabled=   0   'False
         Tab(0).Control(30)=   "txtSpecialCommitment"
         Tab(0).Control(30).Enabled=   0   'False
         Tab(0).Control(31)=   "txtOrgLoc"
         Tab(0).Control(31).Enabled=   0   'False
         Tab(0).Control(32)=   "txtSupLoc"
         Tab(0).Control(32).Enabled=   0   'False
         Tab(0).Control(33)=   "dtpOeDate"
         Tab(0).Control(33).Enabled=   0   'False
         Tab(0).Control(34)=   "txtbranchOeNo"
         Tab(0).Control(34).Enabled=   0   'False
         Tab(0).Control(35)=   "txtSearch"
         Tab(0).Control(35).Enabled=   0   'False
         Tab(0).Control(36)=   "cboResolution"
         Tab(0).Control(36).Enabled=   0   'False
         Tab(0).Control(37)=   "cboResponse"
         Tab(0).Control(37).Enabled=   0   'False
         Tab(0).Control(38)=   "txtOrderValue"
         Tab(0).Control(38).Enabled=   0   'False
         Tab(0).Control(39)=   "txtCommitDate"
         Tab(0).Control(39).Enabled=   0   'False
         Tab(0).Control(40)=   "txt_POno"
         Tab(0).Control(40).Enabled=   0   'False
         Tab(0).Control(41)=   "chk_assign"
         Tab(0).Control(41).Enabled=   0   'False
         Tab(0).ControlCount=   42
         TabCaption(1)   =   "Machine Details"
         TabPicture(1)   =   "frmInstall.frx":01AE
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "fraCtlDtl"
         Tab(1).Control(1)=   "fraEntryDtl"
         Tab(1).Control(2)=   "Shape3"
         Tab(1).ControlCount=   3
         TabCaption(2)   =   "Spectrum Details"
         TabPicture(2)   =   "frmInstall.frx":01CA
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "msfSundtls"
         Tab(2).Control(1)=   "Shape8"
         Tab(2).ControlCount=   2
         Begin VB.CheckBox chk_assign 
            Caption         =   "Assign Full OE To CHD"
            Height          =   375
            Left            =   1680
            TabIndex        =   229
            Top             =   5400
            Width           =   2295
         End
         Begin VB.TextBox txt_POno 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1680
            MaxLength       =   50
            TabIndex        =   182
            Tag             =   "Order Value"
            Top             =   4920
            Width           =   4815
         End
         Begin VB.TextBox txtCommitDate 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   4800
            MaxLength       =   50
            TabIndex        =   24
            Tag             =   "Order Value"
            Top             =   3645
            Width           =   1695
         End
         Begin VB.TextBox txtOrderValue 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1680
            MaxLength       =   50
            TabIndex        =   23
            Tag             =   "Order Value"
            Top             =   3645
            Width           =   1935
         End
         Begin VB.ComboBox cboResponse 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   1680
            Style           =   2  'Dropdown List
            TabIndex        =   21
            Tag             =   "SLA Type"
            Top             =   3300
            Width           =   1935
         End
         Begin VB.ComboBox cboResolution 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   4800
            Style           =   2  'Dropdown List
            TabIndex        =   22
            Tag             =   "SLA Type"
            Top             =   3300
            Width           =   1695
         End
         Begin VB.TextBox txtSearch 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   7920
            MaxLength       =   50
            TabIndex        =   7
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   780
            Width           =   3360
         End
         Begin VB.TextBox txtbranchOeNo 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1680
            TabIndex        =   15
            Tag             =   "Branch OE No"
            Top             =   2360
            Width           =   1935
         End
         Begin MSComCtl2.DTPicker dtpOeDate 
            Height          =   285
            Left            =   4800
            TabIndex        =   14
            Top             =   2010
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   503
            _Version        =   393216
            CustomFormat    =   "dd/MMM/yyyy"
            Format          =   73990147
            CurrentDate     =   37601
         End
         Begin VB.TextBox txtSupLoc 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   4800
            MaxLength       =   50
            TabIndex        =   20
            Tag             =   "Supporting Location"
            Top             =   2980
            Width           =   1440
         End
         Begin VB.TextBox txtOrgLoc 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1680
            MaxLength       =   50
            TabIndex        =   19
            Tag             =   "Originating Location"
            Top             =   2980
            Width           =   1680
         End
         Begin VB.TextBox txtSpecialCommitment 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1680
            MaxLength       =   50
            TabIndex        =   25
            Tag             =   "Remarks"
            Top             =   3945
            Width           =   4815
         End
         Begin VB.TextBox txtInstno 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   1680
            Locked          =   -1  'True
            TabIndex        =   11
            Top             =   1760
            Width           =   1935
         End
         Begin VB.TextBox txtOeNo 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1680
            TabIndex        =   13
            Tag             =   "OE No"
            Top             =   2055
            Width           =   1935
         End
         Begin VB.TextBox txtCustomerName 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1680
            Locked          =   -1  'True
            MaxLength       =   100
            TabIndex        =   8
            Tag             =   "Customer Name"
            Top             =   840
            Width           =   3480
         End
         Begin VB.CommandButton cmdInsert 
            Caption         =   "Insert"
            Height          =   285
            Left            =   5520
            Style           =   1  'Graphical
            TabIndex        =   77
            Top             =   825
            Width           =   960
         End
         Begin VB.TextBox txtDept 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1680
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   9
            Tag             =   "Department"
            Top             =   1160
            Width           =   4800
         End
         Begin VB.TextBox txtArea 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1680
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   10
            Tag             =   "Area Name"
            Top             =   1460
            Width           =   4800
         End
         Begin VB.ComboBox cboSlaType 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   1680
            Style           =   2  'Dropdown List
            TabIndex        =   17
            Tag             =   "SLA Type"
            Top             =   2640
            Width           =   1935
         End
         Begin VB.TextBox txtSlaRemarks 
            Appearance      =   0  'Flat
            Height          =   615
            Left            =   1680
            MultiLine       =   -1  'True
            TabIndex        =   26
            Top             =   4245
            Width           =   4815
         End
         Begin VB.Frame fraCtlDtl 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   3375
            Left            =   -74760
            TabIndex        =   70
            Top             =   315
            Width           =   11055
            Begin VB.TextBox dtInvoice_ins 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   4800
               MaxLength       =   50
               TabIndex        =   239
               Tag             =   "Despatched On"
               Top             =   2520
               Width           =   1680
            End
            Begin VB.CommandButton cmdinvoice_ins 
               Caption         =   "...."
               Height          =   285
               Left            =   6480
               TabIndex        =   238
               Top             =   2520
               Width           =   255
            End
            Begin VB.ComboBox drp_chd2 
               Height          =   315
               ItemData        =   "frmInstall.frx":01E6
               Left            =   8160
               List            =   "frmInstall.frx":01F0
               Style           =   2  'Dropdown List
               TabIndex        =   233
               Top             =   2520
               Width           =   1095
            End
            Begin VB.TextBox dtEDD 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1680
               MaxLength       =   50
               TabIndex        =   221
               Tag             =   "Warranty Start Date"
               ToolTipText     =   "Maximum Length 50"
               Top             =   2520
               Width           =   1680
            End
            Begin VB.CommandButton cmddtEDD 
               Caption         =   "...."
               Height          =   285
               Left            =   3360
               TabIndex        =   220
               Top             =   2520
               Width           =   255
            End
            Begin MSComCtl2.MonthView mnvDate 
               Height          =   2370
               Left            =   3600
               TabIndex        =   166
               Top             =   -360
               Visible         =   0   'False
               Width           =   2910
               _ExtentX        =   5133
               _ExtentY        =   4180
               _Version        =   393216
               ForeColor       =   -2147483630
               BackColor       =   -2147483633
               Appearance      =   1
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Verdana"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               StartOfWeek     =   73990145
               CurrentDate     =   37605
            End
            Begin VB.ComboBox cbo_backln 
               Height          =   315
               ItemData        =   "frmInstall.frx":01FD
               Left            =   8160
               List            =   "frmInstall.frx":0207
               TabIndex        =   204
               Top             =   2160
               Width           =   1095
            End
            Begin VB.TextBox tphn 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   5040
               MaxLength       =   100
               TabIndex        =   203
               Tag             =   "Approximate AMC Value"
               ToolTipText     =   "Maximum Length 50"
               Top             =   2160
               Width           =   1920
            End
            Begin VB.TextBox txt_SPEDt 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   7560
               MaxLength       =   50
               TabIndex        =   202
               Tag             =   "Warranty Start Date"
               ToolTipText     =   "Maximum Length 50"
               Top             =   2880
               Visible         =   0   'False
               Width           =   1680
            End
            Begin VB.CommandButton cmdSPEDt 
               Caption         =   "...."
               Height          =   285
               Left            =   9240
               TabIndex        =   201
               Top             =   2880
               Visible         =   0   'False
               Width           =   255
            End
            Begin VB.TextBox txt_oemvendor 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   285
               Left            =   1200
               MaxLength       =   50
               TabIndex        =   199
               Top             =   2880
               Visible         =   0   'False
               Width           =   1335
            End
            Begin VB.TextBox tper 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1680
               MaxLength       =   200
               TabIndex        =   195
               Tag             =   "Installation Address"
               Top             =   2160
               Width           =   1935
            End
            Begin VB.OptionButton Option4 
               Caption         =   "ESD"
               Height          =   255
               Left            =   8640
               TabIndex        =   186
               Top             =   1800
               Width           =   735
            End
            Begin VB.OptionButton Option3 
               Caption         =   "GSD"
               Height          =   255
               Left            =   7920
               TabIndex        =   185
               Top             =   1800
               Width           =   735
            End
            Begin VB.TextBox txtServicePack1 
               Appearance      =   0  'Flat
               ForeColor       =   &H00FF0000&
               Height          =   285
               Left            =   4680
               MaxLength       =   35
               TabIndex        =   177
               Tag             =   "M/C Number"
               Text            =   "  "
               Top             =   2880
               Visible         =   0   'False
               Width           =   1455
            End
            Begin VB.CommandButton cmdDespatcheddDt 
               Caption         =   "...."
               Height          =   285
               Left            =   3360
               TabIndex        =   97
               Top             =   1140
               Width           =   255
            End
            Begin VB.ComboBox cboInstallType 
               Appearance      =   0  'Flat
               ForeColor       =   &H00000000&
               Height          =   315
               Left            =   1680
               Style           =   2  'Dropdown List
               TabIndex        =   43
               Tag             =   "Installation Type"
               Top             =   1740
               Width           =   1935
            End
            Begin VB.ComboBox cboProgCat 
               Appearance      =   0  'Flat
               ForeColor       =   &H00000000&
               Height          =   315
               ItemData        =   "frmInstall.frx":0214
               Left            =   8760
               List            =   "frmInstall.frx":0216
               Style           =   2  'Dropdown List
               TabIndex        =   29
               Tag             =   "Product Category"
               Top             =   165
               Width           =   1935
            End
            Begin VB.TextBox txtMcNumber 
               Appearance      =   0  'Flat
               ForeColor       =   &H00FF0000&
               Height          =   285
               Left            =   8760
               TabIndex        =   38
               Tag             =   "M/C Number"
               Top             =   1140
               Width           =   2175
            End
            Begin VB.TextBox txtQty 
               Appearance      =   0  'Flat
               ForeColor       =   &H00FF0000&
               Height          =   285
               Left            =   10440
               TabIndex        =   42
               Tag             =   "Quantity"
               Top             =   1440
               Width           =   495
            End
            Begin VB.TextBox txtConfig 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1680
               MaxLength       =   500
               TabIndex        =   33
               Tag             =   "Configuration"
               ToolTipText     =   "Maximum Length 50"
               Top             =   840
               Width           =   1920
            End
            Begin VB.CommandButton cmdInstStDate 
               Caption         =   "...."
               Height          =   285
               Left            =   3360
               TabIndex        =   93
               Top             =   1440
               Width           =   255
            End
            Begin VB.TextBox txtmths 
               Appearance      =   0  'Flat
               ForeColor       =   &H00FF0000&
               Height          =   285
               Left            =   5040
               MaxLength       =   2
               TabIndex        =   40
               Tag             =   "No OF Months"
               Top             =   1440
               Width           =   1935
            End
            Begin VB.TextBox txtInstEndDt 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   8760
               MaxLength       =   50
               TabIndex        =   41
               Tag             =   "Warranty End Datea3sdf\jkl;a"
               ToolTipText     =   "Maximum Length 50"
               Top             =   1440
               Width           =   1080
            End
            Begin VB.TextBox txtInstStDt 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1680
               MaxLength       =   50
               TabIndex        =   39
               Tag             =   "Warranty Start Date"
               ToolTipText     =   "Maximum Length 50"
               Top             =   1440
               Width           =   1680
            End
            Begin VB.TextBox txtDespatchedFrom 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   5040
               MaxLength       =   50
               TabIndex        =   37
               Tag             =   "Despatched From"
               ToolTipText     =   "Maximum Length 50"
               Top             =   1140
               Width           =   1680
            End
            Begin VB.TextBox txtDespatchedDt 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1680
               MaxLength       =   50
               TabIndex        =   36
               Tag             =   "Despatched sOn"
               ToolTipText     =   "Maximum Length 50"
               Top             =   1140
               Width           =   1680
            End
            Begin VB.TextBox txtInvNo 
               Appearance      =   0  'Flat
               ForeColor       =   &H00FF0000&
               Height          =   285
               Left            =   8760
               TabIndex        =   35
               Tag             =   "Invoice No"
               Top             =   840
               Width           =   1935
            End
            Begin VB.TextBox txtSalePrice 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   5040
               MaxLength       =   50
               TabIndex        =   34
               Tag             =   "Sale Price"
               ToolTipText     =   "Maximum Length 50"
               Top             =   840
               Width           =   2175
            End
            Begin VB.CommandButton cmdsubmit 
               Caption         =   "Ok"
               Height          =   255
               Left            =   9840
               Style           =   1  'Graphical
               TabIndex        =   45
               Top             =   2160
               Width           =   975
            End
            Begin VB.TextBox txtAddress 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   5040
               MaxLength       =   254
               TabIndex        =   28
               Tag             =   "Installation Address"
               Top             =   240
               Width           =   2175
            End
            Begin VB.TextBox txtCustArea 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1680
               MaxLength       =   50
               TabIndex        =   27
               Tag             =   "Installation Area"
               ToolTipText     =   "Maximum Length 50"
               Top             =   240
               Width           =   1680
            End
            Begin VB.TextBox txtPrdType 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1680
               MaxLength       =   50
               TabIndex        =   30
               Tag             =   "Product Type"
               ToolTipText     =   "Maximum Length 50"
               Top             =   540
               Width           =   1680
            End
            Begin VB.TextBox txtPrdMake 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   5040
               MaxLength       =   50
               TabIndex        =   31
               Tag             =   "Product Make"
               ToolTipText     =   "Maximum Length 50"
               Top             =   540
               Width           =   1920
            End
            Begin VB.TextBox txtPrdModel 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   8760
               MaxLength       =   50
               TabIndex        =   32
               Tag             =   "Model"
               ToolTipText     =   "Maximum Length 50"
               Top             =   540
               Width           =   1680
            End
            Begin VB.TextBox txtReason 
               Appearance      =   0  'Flat
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   5040
               MaxLength       =   100
               TabIndex        =   44
               Top             =   1755
               Width           =   1935
            End
            Begin VB.Label Label20 
               AutoSize        =   -1  'True
               Caption         =   "CHD"
               Height          =   195
               Left            =   7560
               TabIndex        =   232
               Top             =   2520
               Width           =   390
            End
            Begin VB.Label Label3 
               BackStyle       =   0  'Transparent
               Caption         =   "Exp.Dt.Delivery                                   Invoice Date"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   240
               TabIndex        =   222
               Top             =   2520
               Width           =   4575
            End
            Begin VB.Image imgHelpOemMake 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   2520
               Stretch         =   -1  'True
               Top             =   2880
               Visible         =   0   'False
               Width           =   255
            End
            Begin VB.Label Label18 
               Caption         =   "Backline"
               Height          =   255
               Index           =   3
               Left            =   7320
               TabIndex        =   205
               Top             =   2160
               Width           =   855
            End
            Begin VB.Shape Shape7 
               BorderColor     =   &H00008000&
               BorderWidth     =   2
               Height          =   3225
               Left            =   0
               Top             =   120
               Width           =   11055
            End
            Begin VB.Label Label18 
               Caption         =   "OEM/Vendor                            OEM/Vendor Ref No.                          Ser.Pack Enddt       "
               Height          =   255
               Index           =   2
               Left            =   120
               TabIndex        =   200
               Top             =   2880
               Visible         =   0   'False
               Width           =   9375
            End
            Begin VB.Label Label19 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Contact Person                                          Phone No"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   -120
               TabIndex        =   196
               Top             =   2160
               Width           =   4635
            End
            Begin VB.Label Label60 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Inst. Type                                            Pending Reason "
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   120
               TabIndex        =   96
               Top             =   1800
               Width           =   4935
            End
            Begin VB.Label Label26 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Config.                                                  Unit Price"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   120
               TabIndex        =   94
               Top             =   885
               Width           =   4425
            End
            Begin VB.Label Label44 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   $"frmInstall.frx":0218
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   120
               TabIndex        =   91
               Top             =   1455
               Width           =   10185
            End
            Begin VB.Image imgHelpDespatchedFrom 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   6720
               Stretch         =   -1  'True
               Top             =   1140
               Width           =   255
            End
            Begin VB.Label Label21 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Despatched On                                      Dispatched Fr.                                     M/C Number"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   120
               TabIndex        =   90
               Top             =   1155
               Width           =   8115
            End
            Begin VB.Label Label40 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Invoice No "
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   7320
               TabIndex        =   89
               Top             =   885
               Width           =   975
            End
            Begin VB.Label Label14 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Product Cat"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   7320
               TabIndex        =   76
               Top             =   225
               Width           =   1005
            End
            Begin VB.Label lblModel1 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Product Model"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   7320
               TabIndex        =   75
               Top             =   540
               Width           =   1200
            End
            Begin VB.Label Label13 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Product Type"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   120
               TabIndex        =   74
               Top             =   585
               Width           =   1125
            End
            Begin VB.Label Label16 
               BackStyle       =   0  'Transparent
               Caption         =   "Product Make"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   3720
               TabIndex        =   73
               Top             =   555
               Width           =   1215
            End
            Begin VB.Label lblCustArea 
               BackStyle       =   0  'Transparent
               Caption         =   "Inst. Area"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   120
               TabIndex        =   72
               Top             =   255
               Width           =   855
            End
            Begin VB.Label Label23 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Inst. Address"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3720
               TabIndex        =   71
               Top             =   285
               Width           =   1140
            End
            Begin VB.Image imgHelpCustArea 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   3345
               Stretch         =   -1  'True
               Top             =   240
               Width           =   255
            End
            Begin VB.Image imgHelpPrdType 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   3345
               Stretch         =   -1  'True
               Top             =   540
               Width           =   255
            End
            Begin VB.Image imgHelpPrdMake 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   6960
               Stretch         =   -1  'True
               Top             =   540
               Width           =   255
            End
            Begin VB.Image imgHelpPrdModel 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   10425
               Stretch         =   -1  'True
               Top             =   540
               Width           =   255
            End
         End
         Begin VB.Frame fraEntryDtl 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   2295
            Left            =   -75120
            TabIndex        =   68
            Top             =   3480
            Width           =   11535
            Begin VB.TextBox txtaddrsearch 
               Height          =   285
               Left            =   4440
               TabIndex        =   197
               Top             =   240
               Width           =   1575
            End
            Begin MSFlexGridLib.MSFlexGrid msfEntryDtl 
               Height          =   1695
               Left            =   120
               TabIndex        =   69
               Top             =   555
               Width           =   10815
               _ExtentX        =   19076
               _ExtentY        =   2990
               _Version        =   393216
               Cols            =   13
               FixedCols       =   0
               ForeColor       =   0
               BackColorBkg    =   16777215
               GridColor       =   8421504
               AllowUserResizing=   1
               Appearance      =   0
            End
            Begin VB.Label Label4 
               AutoSize        =   -1  'True
               Caption         =   "Address"
               Height          =   195
               Left            =   3600
               TabIndex        =   198
               Top             =   240
               Width           =   690
            End
            Begin VB.Shape Shape9 
               BorderColor     =   &H00008000&
               BorderWidth     =   2
               Height          =   2265
               Left            =   0
               Top             =   195
               Width           =   11055
            End
         End
         Begin VB.ComboBox cboPmFrequency 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   4800
            Style           =   2  'Dropdown List
            TabIndex        =   18
            Tag             =   "PM Frequency"
            ToolTipText     =   "Select Mode Of Payment"
            Top             =   2640
            Width           =   1695
         End
         Begin MSComCtl2.DTPicker dtpBranchOeDate 
            Height          =   285
            Left            =   4800
            TabIndex        =   16
            Top             =   2310
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   503
            _Version        =   393216
            CustomFormat    =   "dd/MMM/yyyy"
            Format          =   73990147
            CurrentDate     =   37601
         End
         Begin MSComCtl2.DTPicker dtpDate 
            Height          =   285
            Left            =   4800
            TabIndex        =   12
            Top             =   1740
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   503
            _Version        =   393216
            CustomFormat    =   "dd/MMM/yyyy"
            Format          =   73990147
            CurrentDate     =   37601
         End
         Begin MSComctlLib.ListView lstCommon 
            Height          =   4695
            Left            =   6600
            TabIndex        =   98
            Top             =   1140
            Width           =   4695
            _ExtentX        =   8281
            _ExtentY        =   8281
            LabelWrap       =   -1  'True
            HideSelection   =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
            BorderStyle     =   1
            Appearance      =   0
            NumItems        =   6
            BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               Text            =   "Customer Name"
               Object.Width           =   3000
            EndProperty
            BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   1
               Text            =   "Department"
               Object.Width           =   2293
            EndProperty
            BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   2
               Text            =   "Area"
               Object.Width           =   2293
            EndProperty
            BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   3
               Text            =   "CustCode"
               Object.Width           =   0
            EndProperty
            BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   4
               Text            =   "Deptcode"
               Object.Width           =   0
            EndProperty
            BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   5
               Text            =   "AreaCode"
               Object.Width           =   0
            EndProperty
         End
         Begin MSFlexGridLib.MSFlexGrid msfSundtls 
            Height          =   4335
            Left            =   -74760
            TabIndex        =   162
            Top             =   1200
            Width           =   11055
            _ExtentX        =   19500
            _ExtentY        =   7646
            _Version        =   393216
            Cols            =   13
            FixedRows       =   0
            FixedCols       =   0
            ForeColor       =   0
            BackColorBkg    =   16777215
            GridColor       =   8421504
            AllowUserResizing=   1
            Appearance      =   0
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Commit Date"
            Height          =   195
            Left            =   3720
            TabIndex        =   176
            Top             =   3690
            Width           =   1140
         End
         Begin VB.Label lblSuppLoc 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Supp Loc"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3720
            TabIndex        =   171
            Top             =   3030
            Width           =   780
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Order Value"
            Height          =   195
            Left            =   240
            TabIndex        =   170
            Top             =   3690
            Width           =   1035
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Response                                            Resolution "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   240
            TabIndex        =   167
            Top             =   3360
            Width           =   4410
         End
         Begin VB.Shape Shape8 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   4515
            Left            =   -74880
            Top             =   1080
            Width           =   15
         End
         Begin VB.Label Label39 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Branch O.E. No                                    Date"
            Height          =   195
            Left            =   240
            TabIndex        =   95
            Top             =   2400
            Width           =   3870
         End
         Begin VB.Image imgHelpSupLOc 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   6225
            Stretch         =   -1  'True
            Top             =   2980
            Width           =   255
         End
         Begin VB.Image imgHelpOrgLoc 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   3360
            Stretch         =   -1  'True
            Top             =   2980
            Width           =   255
         End
         Begin VB.Label lblOrgLoc 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Originating Loc "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   240
            TabIndex        =   92
            Top             =   3030
            Width           =   1335
         End
         Begin VB.Image imgHelpCustomer 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   5145
            Stretch         =   -1  'True
            Top             =   840
            Width           =   255
         End
         Begin VB.Label Label7 
            BackStyle       =   0  'Transparent
            Caption         =   "Remarks                             SLA Remarks                                                 PO No"
            Height          =   1395
            Left            =   240
            TabIndex        =   85
            Top             =   3990
            Width           =   1335
            WordWrap        =   -1  'True
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "O.E. No                                               O.E.Date"
            Height          =   195
            Left            =   240
            TabIndex        =   84
            Top             =   2100
            Width           =   4230
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Install No.                                           Date"
            Height          =   195
            Left            =   240
            TabIndex        =   83
            Top             =   1800
            Width           =   3855
         End
         Begin VB.Label lblCustName 
            AutoSize        =   -1  'True
            Caption         =   "Customer Name"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   240
            TabIndex        =   82
            Top             =   870
            Width           =   1395
         End
         Begin VB.Shape Shape2 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   5385
            Left            =   120
            Top             =   720
            Width           =   11265
         End
         Begin VB.Label lblDept 
            AutoSize        =   -1  'True
            Caption         =   "Dept. / Branch"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   240
            TabIndex        =   81
            Top             =   1205
            Width           =   1260
         End
         Begin VB.Label lblArea 
            AutoSize        =   -1  'True
            Caption         =   "Area Name"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   240
            TabIndex        =   80
            Top             =   1505
            Width           =   960
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "SLA Type                                             PM Freq."
            Height          =   195
            Left            =   240
            TabIndex        =   79
            Top             =   2700
            Width           =   4245
         End
         Begin VB.Label Label6 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000004&
            Caption         =   "Customer"
            BeginProperty Font 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   195
            Left            =   6705
            TabIndex        =   78
            Top             =   825
            Width           =   945
         End
         Begin VB.Shape Shape3 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   5505
            Left            =   -74760
            Top             =   960
            Width           =   11175
         End
      End
      Begin VB.Label lblReq 
         AutoSize        =   -1  'True
         Caption         =   "Required"
         Height          =   195
         Index           =   0
         Left            =   480
         TabIndex        =   88
         Top             =   6960
         Width           =   765
      End
      Begin VB.Label lblCustomer 
         AutoSize        =   -1  'True
         Caption         =   "Enquiry ID"
         Height          =   195
         Index           =   0
         Left            =   2880
         TabIndex        =   87
         Top             =   -3210
         Width           =   915
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   9
         Left            =   360
         TabIndex        =   86
         Top             =   6960
         Width           =   105
      End
      Begin VB.Shape Shape1 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   7065
         Left            =   0
         Top             =   120
         Width           =   11775
      End
   End
   Begin VB.Frame fraPanel 
      BorderStyle     =   0  'None
      Height          =   7455
      Left            =   120
      TabIndex        =   113
      Top             =   -480
      Width           =   11895
      Begin VB.OptionButton optCompleted 
         Caption         =   "Completed"
         Height          =   255
         Left            =   8655
         TabIndex        =   180
         Top             =   1800
         Width           =   1560
      End
      Begin VB.OptionButton optPending 
         Caption         =   "Pending"
         Height          =   255
         Left            =   4380
         TabIndex        =   179
         Top             =   1800
         Width           =   1935
      End
      Begin VB.OptionButton optAll 
         Caption         =   "All"
         Height          =   255
         Left            =   120
         TabIndex        =   178
         Top             =   1800
         Value           =   -1  'True
         Width           =   975
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "View"
         Height          =   255
         Index           =   3
         Left            =   6465
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   1440
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Close"
         Height          =   255
         Index           =   5
         Left            =   10725
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   1440
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Print"
         Enabled         =   0   'False
         Height          =   255
         Index           =   4
         Left            =   8655
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   1440
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Delete"
         Height          =   255
         Index           =   2
         Left            =   4380
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   1440
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Modify"
         Height          =   255
         Index           =   1
         Left            =   2310
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   1440
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Insert"
         Height          =   255
         Index           =   0
         Left            =   120
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   1440
         Width           =   1000
      End
      Begin VB.Frame fraCustomer 
         Appearance      =   0  'Flat
         Caption         =   "SEARCH"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   850
         Left            =   120
         TabIndex        =   114
         Top             =   375
         Width           =   11535
         Begin VB.TextBox txtCustomer 
            Appearance      =   0  'Flat
            Height          =   285
            Index           =   0
            Left            =   120
            TabIndex        =   120
            Top             =   480
            Width           =   2415
         End
         Begin VB.TextBox txtCustomer 
            Appearance      =   0  'Flat
            Height          =   285
            Index           =   1
            Left            =   2640
            TabIndex        =   119
            Top             =   480
            Width           =   2535
         End
         Begin VB.TextBox txtCustomer 
            Appearance      =   0  'Flat
            Height          =   285
            Index           =   2
            Left            =   5265
            TabIndex        =   118
            Top             =   480
            Width           =   2415
         End
         Begin VB.CommandButton cmdGo 
            Caption         =   "Reset"
            Height          =   285
            Index           =   1
            Left            =   10440
            Style           =   1  'Graphical
            TabIndex        =   117
            Top             =   480
            Width           =   1000
         End
         Begin VB.CommandButton cmdGo 
            Caption         =   "Start"
            Height          =   285
            Index           =   0
            Left            =   10440
            Style           =   1  'Graphical
            TabIndex        =   116
            Top             =   150
            Width           =   1000
         End
         Begin VB.TextBox txtCustomer 
            Appearance      =   0  'Flat
            Height          =   285
            Index           =   3
            Left            =   7830
            TabIndex        =   115
            Top             =   480
            Width           =   2505
         End
         Begin VB.Label lblCutomer 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Customer Name                   HO OE No                               Installation No                     Branch OE No"
            Height          =   195
            Index           =   4
            Left            =   120
            TabIndex        =   121
            Top             =   240
            Width           =   8910
         End
      End
      Begin MSComctlLib.ListView lvwInstallation 
         Height          =   4815
         Left            =   120
         TabIndex        =   122
         Top             =   2160
         Width           =   11655
         _ExtentX        =   20558
         _ExtentY        =   8493
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   10
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Text            =   "Sr.No"
            Object.Width           =   1059
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "Customer Name"
            Object.Width           =   4410
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "Customer Area"
            Object.Width           =   3000
         EndProperty
         BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   3
            Text            =   "Supp Loc"
            Object.Width           =   2999
         EndProperty
         BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   4
            Text            =   "Instal. No."
            Object.Width           =   1941
         EndProperty
         BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   5
            Text            =   "Org Loc"
            Object.Width           =   2469
         EndProperty
         BeginProperty ColumnHeader(7) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   6
            Text            =   "HO OE No"
            Object.Width           =   1940
         EndProperty
         BeginProperty ColumnHeader(8) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   7
            Text            =   "BR OE No"
            Object.Width           =   1765
         EndProperty
         BeginProperty ColumnHeader(9) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   8
            Text            =   "Status"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(10) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   9
            Text            =   "PO No."
            Object.Width           =   2540
         EndProperty
      End
      Begin VB.CommandButton cmdDesign 
         Enabled         =   0   'False
         Height          =   975
         Left            =   0
         TabIndex        =   123
         Top             =   360
         Width           =   11775
      End
      Begin VB.Label lblFormHeading 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "INSTALLATION"
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   0
         TabIndex        =   124
         Top             =   0
         Width           =   11715
      End
   End
End
Attribute VB_Name = "frmInstall"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Program for Installation Form
'Programmer    :    Joseph John
'Date Created  :    14-Dec-2002
'Date Completed:    16-Dec-2002
'Modified Date :    19-Dec-2002

Option Explicit
Dim area, dep As String '<---'''change by pandian
Dim adrsCustomer As New ADODB.Recordset
Dim adrsamcdept As New ADODB.Recordset
Dim blnValidateFlag As Boolean
Dim strMode As String
Dim strArrCtrl() As String
Dim strDateFlag As String
Dim strDateDtlFlag As String
Dim mod_machine As String
Dim sun_machine As String

Private Sub cboCarryIn_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboChangeCarryIn_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboChangeDollarOrder_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboDollarOrd_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cbo_backln_Click()
If cbo_backln.ListIndex = 0 Then
Label18(2).Visible = True
txt_oemvendor.Visible = True
txtServicePack1.Visible = True
cmdSPEDt.Visible = True
txt_SPEDt.Visible = True
imgHelpOemMake.Visible = True
ElseIf cbo_backln.ListIndex = 1 Then
Label18(2).Visible = False
txt_oemvendor = ""
txt_oemvendor.Visible = False
txtServicePack1 = ""
txtServicePack1.Visible = False
cmdSPEDt.Visible = False
txt_SPEDt = ""
txt_SPEDt.Visible = False
imgHelpOemMake.Visible = False
End If
End Sub

Private Sub cbo_backln1_Click()
If cbo_backln1.ListIndex = 0 Then
Label18(4).Visible = True
txt_oemvendor1.Visible = True
txtServicePack.Visible = True
cmdSPEDt1.Visible = True
txt_SPEDt1.Visible = True
imgHelpOemMake1.Visible = True
ElseIf cbo_backln1.ListIndex = 1 Then
Label18(4).Visible = False
txt_oemvendor1 = ""
txt_oemvendor1.Visible = False
txtServicePack = ""
txtServicePack.Visible = False
cmdSPEDt1.Visible = False
txt_SPEDt1 = ""
txt_SPEDt1.Visible = False
imgHelpOemMake1.Visible = False
End If
End Sub

Private Sub cbo_backln2_Click()
If cbo_backln2.ListIndex = 0 Then
Label18(5).Visible = True
txt_oemvendor2.Visible = True
txtSunServicePack.Visible = True
cmdSPEDt2.Visible = True
txt_SPEDt2.Visible = True
imgHelpOemMake2.Visible = True
ElseIf cbo_backln2.ListIndex = 1 Then
Label18(5).Visible = False
txt_oemvendor2 = ""
txt_oemvendor2.Visible = False
txtSunServicePack = ""
txtSunServicePack.Visible = False
cmdSPEDt2.Visible = False
txt_SPEDt2 = ""
txt_SPEDt2.Visible = False
imgHelpOemMake2.Visible = False

End If
End Sub

Private Sub cboInst_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub



Private Sub cboInstallType_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboLocalPurchase_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboLocPurchase_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboPmFrequency_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then cboPmFrequency.ListIndex = -1
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboProdDtlCat_Click()
    txtPrdTyp = ""
    txtPrdMdl = ""
End Sub

Private Sub cboProdDtlCat_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then cboProdDtlCat.ListIndex = -1
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboProgCat_Change()
If (cboProgCat = "Machine" Or cboProgCat = "Software") Then
cboInstallType = "Installation"
ElseIf cboProgCat = "Peripheral" Then
cboInstallType = "Peripheral"
End If
End Sub

Private Sub cboProgCat_Click()
    txtPrdType = ""
    txtPrdModel = ""
'    If (cboProgCat = "Machine" Or cboProgCat = "Software") Then
'cboInstallType = "Installation"
'ElseIf cboProgCat = "Peripheral" Then
'cboInstallType = "Peripheral"
'End If
End Sub

Private Sub cboProgCat_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then cboProgCat.ListIndex = -1
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboProgCat_LostFocus()
If (cboProgCat = "Machine" Or cboProgCat = "Software") Then
cboInstallType = "Installation"
ElseIf cboProgCat = "Peripheral" Then
cboInstallType = "Upgradation"
End If
End Sub

Private Sub cboResolution_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then cboResolution.ListIndex = -1
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboResponse_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then cboResponse.ListIndex = -1
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboSlaType_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboSunDollar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cmdAction_Click(Index As Integer)
Dim strMsg As String
Call doClear(Me)
Call doClearTag
lstCommon.ListItems.Clear
cmdInsert.Enabled = True
SSTInst.Tab = 0
fraCtlDtl.Enabled = True
cboResolution.ListIndex = -1
cboResponse.ListIndex = -1
'dtpCommitDate = glblServerDate

Select Case Index
       Case 0
            strMode = "INSERT"
            txtaddrsearch.Enabled = False
            fraInstallation.Visible = True
'            txtOrgLoc = udtsourceInfo.strSourceName
'            lblOrgLoc.Tag = udtsourceInfo.strSourceID
'            txtSupLoc = udtsourceInfo.strSourceName
'            lblSuppLoc.Tag = udtsourceInfo.strSourceID
'            cboCustType.ListIndex = 0
           ' cboLocPurchase.ListIndex = 1
           ' cboDollarOrd.ListIndex = 1
            If txtSearch.Enabled = True Then txtSearch.SetFocus
            Call doAssignServerDate
       Case 1
            If lvwInstallation.SelectedItem Is Nothing Then Exit Sub
             If lvwInstallation.SelectedItem.SubItems(8) = "Cancelled" Then
             MsgBox "You can't modify,the order is cancelled"
             Exit Sub
             End If
            strMode = "MODIFY"
            txtaddrsearch.Enabled = True
            Call doLoadrecord
            fraInstallation.Visible = True
            
       Case 2
            If lvwInstallation.SelectedItem Is Nothing Then Exit Sub
            strMode = "DELETE"
            strMsg = MsgBox("Installation No :- " & lvwInstallation.SelectedItem.SubItems(4) & vbCrLf & "Do You Want To Delete The Record", vbYesNo, "CSMS")
                
            If strMsg = vbYes Then Call doDeleterecord
            
       Case 3
            If lvwInstallation.SelectedItem Is Nothing Then Exit Sub
            strMode = "VIEW"
            fraCtlDtl.Enabled = False
            cmdInsert.Enabled = False
            Call doLoadrecord
            Call doLockme
            fraInstallation.Visible = True
            lvwInstallation.Enabled = True
       Case 5
            Unload Me
            Exit Sub
       End Select
       
       'lblHeading.Caption = strMode
End Sub

Private Function doDeleterecord()
Dim adrsPra As New ADODB.Recordset
Dim strNo As String
Dim strsql As String

    strNo = lvwInstallation.SelectedItem.SubItems(4)
    
    strsql = "update b set t_conflag = 'OCN' from Tbl_installation as a " & _
"inner join Tbl_installation_OldConfiguration as b on a.n_recordid = b.n_recordid   Where a.T_ICNo = '" & strNo & "'"
    Call doSqlUpdate(strsql)
    
'    strsql = " Delete from Tbl_installation_OldConfiguration Where n_recordid in (Select n_recordid from " & _
'             " Tbl_installation Where T_ICNo = '" & strNo & "' )"
'    Call doSqlDelete(strsql)
'" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & "
    
    
    strsql = "Update Tbl_installation set d_updateddate = " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " where T_ICNo = '" & strNo & "' "
    Call doSqlDelete(strsql)
    
    Call doMsgDisplay("ASSL2026")
    Call doLoadData("ServerDate")
    
End Function

Private Function doAssignServerDate()
    dtpDate.Value = glblServerDate
    dtpBranchOeDate = glblServerDate
    dtpOeDate = glblServerDate
End Function

Private Function doClearTag()
   ' lblCstDept.Tag = ""
    lblCstArea.Tag = ""
    lblCustArea.Tag = ""
    'lblCustDept.Tag = ""
    lblOrgLoc.Tag = ""
    lblSuppLoc.Tag = ""
    lblOrgLoc.Tag = ""
    lblSuppLoc.Tag = ""
'    cboCustType.ListIndex = -1
    cboPmFrequency.ListIndex = -1

End Function

Private Sub doLockme()
    Call doLockControl
    ReDim strArrCtrl(UBound(arrCtrls))
    strArrCtrl = arrCtrls
    Erase arrCtrls
End Sub

Private Sub doUnlockme()
    arrCtrls = strArrCtrl
    Call doUnlockControls
    Erase strArrCtrl
End Sub

Private Function doLockControl()

Dim ctlFrm As Control
Dim frmCtrlCnt As Integer

frmCtrlCnt = 0
For Each ctlFrm In Me
    If Not TypeOf ctlFrm Is Line And Not TypeOf ctlFrm Is Shape And Not TypeOf ctlFrm Is Label _
       And Not TypeOf ctlFrm Is CommandButton And Not TypeOf ctlFrm Is SSTab And Not TypeOf ctlFrm Is Frame Then
       
       If ctlFrm.Enabled = True Then
          ctlFrm.Enabled = False
       ElseIf ctlFrm.Enabled = False Then
          ReDim Preserve arrCtrls(frmCtrlCnt) As String
          arrCtrls(frmCtrlCnt) = ctlFrm.Name
          frmCtrlCnt = frmCtrlCnt + 1
       End If
    End If
Next
End Function

Private Function doUnlockControls()

If UBound(arrCtrls) = 0 Then Exit Function

Dim frmCtrlCnt As Integer
Dim ctlFrm As Control
Dim strCtrl As String
Dim jLoop As Integer
frmCtrlCnt = UBound(arrCtrls)

For Each ctlFrm In Me
'    If Not TypeOf ctlFrm Is Shape And Not TypeOf ctlFrm Is Line Then
    If Not TypeOf ctlFrm Is Line And Not TypeOf ctlFrm Is Shape And Not TypeOf ctlFrm Is Label _
       And Not TypeOf ctlFrm Is CommandButton And Not TypeOf ctlFrm Is SSTab And Not TypeOf ctlFrm Is Frame Then
       
       For jLoop = 0 To frmCtrlCnt
           If ctlFrm.Name = arrCtrls(jLoop) Then
              strCtrl = ""
              Exit For
           Else
              strCtrl = ctlFrm.Name
           End If
       Next
       If strCtrl = ctlFrm.Name Then
          ctlFrm.Enabled = True
       End If
    End If
Next
Erase arrCtrls
End Function

Private Function doLoadrecord()
Dim adrsHeader As New ADODB.Recordset
Dim adrsDtls As New ADODB.Recordset
Dim adrsDept As New ADODB.Recordset
Dim adrsSun As New ADODB.Recordset
Dim strConNo As String
Dim strsql As String
Dim iLoop As Integer

    strConNo = lvwInstallation.SelectedItem.SubItems(4)
    'Loading The Header
    
'    N_recordid  T_ICNo  D_InstallDate   T_CustCode  T_AreaCode  T_DeptCode  T_Custname  T_AreaName  T_DeptName  T_OriginatingAName  T_SupportingANAme   T_orgAreaCode   T_supAreaCode
'    T_ICSNo T_OENO  D_OEDate    T_BrOENo    D_BrOEDate  T_SLAType   T_Servicetype   T_PMFrequency   T_Remarks   T_SLARemarks    T_sourceid  D_updateddate   T_year

    
    strsql = " Select a.chdfull,a.chdflg,a.t_pono,a.n_recordid,a.T_ICNo,a.D_InstallDate,a.T_CustCode,a.T_AreaCode," & _
        " a.T_DeptCode,a.T_OENO,a.D_OEDate,a.D_OEDate,a.T_BrOENo,a.D_BrOEDate,a.commiteddate," & _
        " a.T_OriginatingAName,a.T_SupportingANAme,a.T_orgAreaCode,a.T_supAreaCode,a.T_SLAType," & _
        " a.T_PMFrequency,a.T_Remarks,a.T_SLARemarks,a.T_response,a.T_resolution,b.T_CustName,c.T_AreaName, " & _
        " d.T_DeptName,a.T_ICSNo FROM Tbl_installation as a,tbl_CustName as b,tbl_CustArea as c," & _
        " tbl_CustDept as d WHERE a.T_CustCode=b.T_CustCode AND a.T_AreaCode=c.T_AreaCode " & _
        " AND  a.T_DeptCode = d.T_DeptCode  AND  a.T_ICNo = '" & strConNo & "'"
        
    
    Call doSqlSelect(strsql, adrsHeader)
    
        
    'Loading The Detail
    
'    N_ICConfigNo    n_recordid  T_machinemodelname  T_MachineNumber T_OriginatingAName  T_SupportingANAme   T_Address   T_AreaCode  T_DeptCode
'    D_WarrantyStDate    D_WarrantyEndDate   N_WarrantyPeriod    T_InsFlag   T_ConfigDetails T_OlsrFlag  T_Remarks   T_conflag   T_Cancel_Reason_Code    D_condate
'    N_Saleprice N_AMCValue  T_DollarFlag    T_OlsrRefNo T_WarrantyType  T_LocalPurchase T_Despatched    T_DespatchedDt  T_InvNo T_DeliveredDt   T_sourceid  T_year  T_Flag

    
    strsql = " Select a.T_InvDt,a.chdflg,a.d_edd,a.f_backline,a.t_oemvendor,a.d_SPEDt,a.t_conper,a.t_phno,a.divi,a.t_conver,e.T_ICNo,a.N_ICConfigNo,a.n_recordid,a.t_machinemodel,d.T_MachineModelname,a.T_Machinenumber," & _
        " a.T_HostId,a.T_ConfigDetails,a.T_OriginatingAName,a.T_SupportingANAme,a.T_Address,a.N_WarrantyPeriod, " & _
        " a.T_AreaCode,a.T_DeptCode,a.D_WarrantyStDate,a.D_WarrantyEndDate,a.T_InsFlag," & _
        " a.T_OlsrFlag,a.N_Saleprice,a.N_AMCValue,a.T_DollarFlag,a.T_OlsrRefNo,a.T_WarrantyType," & _
        " a.T_LocalPurchase,a.T_Despatched,a.T_DespatchedDt,a.T_DespatchedAName,a.T_InvNo,a.T_Remarks,a.t_servicepack," & _
        " a.T_DeliveredDt,a.T_Flag as insFlag,b.T_AreaName,c.T_DeptName,d.t_mtype,d.t_vendorname,d.t_flag  FROM   " & _
        " Tbl_installation_OldConfiguration as a,tbl_CustArea as b,tbl_CustDept as c," & _
        " Tbl_machine_model as d,Tbl_installation as e Where e.T_ICNo ='" & strConNo & "'  AND " & _
        " a.n_recordid = e.n_recordid AND a.T_AreaCode = b.T_AreaCode  AND " & _
        " a.T_DeptCode = c.T_DeptCode AND a.T_MachineModel = d.n_recordid  " & _
        "  "
    strsql = strsql & " UNION  "
    strsql = strsql & " Select  a.T_InvDt,a.chdflg,a.d_edd,a.f_backline,a.t_oemvendor,a.d_SPEDt,a.t_conper,a.t_phno,a.divi,a.t_conver,e.T_ICNo,a.N_ICConfigNo,a.n_recordid,a.t_machinemodel,d.T_MachineModelname,a.T_Machinenumber," & _
        " a.T_HostId,a.T_ConfigDetails,a.T_OriginatingAName,a.T_SupportingANAme,a.T_Address,a.N_WarrantyPeriod, " & _
        " a.T_AreaCode,a.T_DeptCode,a.D_WarrantyStDate,a.D_WarrantyEndDate,a.T_InsFlag," & _
        " a.T_OlsrFlag,a.N_Saleprice,a.N_AMCValue,a.T_DollarFlag,a.T_OlsrRefNo,a.T_WarrantyType," & _
        " a.T_LocalPurchase,a.T_Despatched,a.T_DespatchedDt,a.T_DespatchedAName,a.T_InvNo,a.T_Remarks,a.t_servicepack," & _
        " a.T_DeliveredDt,a.T_Flag as insFlag,'' as T_AreaName,c.T_DeptName,d.t_mtype,d.t_vendorname,d.t_flag  FROM   " & _
        " Tbl_installation_OldConfiguration as a,tbl_CustDept as c," & _
        " Tbl_machine_model as d,Tbl_installation as e Where e.T_ICNo ='" & strConNo & "'  AND " & _
        " a.n_recordid = e.n_recordid AND (a.T_AreaCode is null  OR a.T_AreaCode ='')  AND " & _
        " a.T_DeptCode = c.T_DeptCode AND a.T_MachineModel = d.n_recordid  " & _
        "  "
    strsql = strsql & " UNION  "
    strsql = strsql & " Select  a.T_InvDt,a.chdflg,a.d_edd,a.f_backline,a.t_oemvendor,a.d_SPEDt,a.t_conper,a.t_phno,a.divi,a.t_conver,e.T_ICNo,a.N_ICConfigNo,a.n_recordid,a.t_machinemodel,d.T_MachineModelname,a.T_Machinenumber," & _
        " a.T_HostId,a.T_ConfigDetails,a.T_OriginatingAName,a.T_SupportingANAme,a.T_Address,a.N_WarrantyPeriod, " & _
        " a.T_AreaCode,a.T_DeptCode,a.D_WarrantyStDate,a.D_WarrantyEndDate,a.T_InsFlag," & _
        " a.T_OlsrFlag,a.N_Saleprice,a.N_AMCValue,a.T_DollarFlag,a.T_OlsrRefNo,a.T_WarrantyType," & _
        " a.T_LocalPurchase,a.T_Despatched,a.T_DespatchedDt,a.T_DespatchedAName,a.T_InvNo,a.T_Remarks,a.t_servicepack," & _
        " a.T_DeliveredDt,a.T_Flag as insFlag,b.T_AreaName,'' as T_DeptName,d.t_mtype,d.t_vendorname,d.t_flag  FROM   " & _
        " Tbl_installation_OldConfiguration as a,tbl_CustArea as b," & _
        " Tbl_machine_model as d,Tbl_installation as e Where e.T_ICNo ='" & strConNo & "'  AND " & _
        " a.n_recordid = e.n_recordid AND a.T_AreaCode = b.T_AreaCode  AND " & _
        " (a.T_DeptCode is null OR a.T_DeptCode='') AND a.T_MachineModel = d.n_recordid  " & _
        "  "
        
    strsql = strsql & " UNION  "
    strsql = strsql & " Select  a.T_InvDt,a.chdflg,a.d_edd,a.f_backline,a.t_oemvendor,a.d_SPEDt,a.t_conper,a.t_phno,a.divi,a.t_conver,e.T_ICNo,a.N_ICConfigNo,a.n_recordid,a.t_machinemodel,d.T_MachineModelname,a.T_Machinenumber," & _
        " a.T_HostId,a.T_ConfigDetails,a.T_OriginatingAName,a.T_SupportingANAme,a.T_Address,a.N_WarrantyPeriod, " & _
        " a.T_AreaCode,a.T_DeptCode,a.D_WarrantyStDate,a.D_WarrantyEndDate,a.T_InsFlag," & _
        " a.T_OlsrFlag,a.N_Saleprice,a.N_AMCValue,a.T_DollarFlag,a.T_OlsrRefNo,a.T_WarrantyType," & _
        " a.T_LocalPurchase,a.T_Despatched,a.T_DespatchedDt,a.T_DespatchedAName,a.T_InvNo,a.T_Remarks,a.t_servicepack," & _
        " a.T_DeliveredDt,a.T_Flag as insFlag,'' as T_AreaName,'' as T_DeptName,d.t_mtype,d.t_vendorname,d.t_flag  FROM   " & _
        " Tbl_installation_OldConfiguration as a," & _
        " Tbl_machine_model as d,Tbl_installation as e Where e.T_ICNo ='" & strConNo & "'  AND " & _
        " a.n_recordid = e.n_recordid AND (a.T_AreaCode is null OR a.T_AreaCode ='')  AND " & _
        " (a.T_DeptCode is null OR a.T_DeptCode='') AND a.T_MachineModel = d.n_recordid  " & _
        " ORDER BY  a.N_ICConfigNo  "

    
    Call doSqlSelect(strsql, adrsDtls)
    
    strsql = " Select a.N_ICConfigNo,a.n_recordid,a.T_ServiceType,a.D_WarrantyStDate," & _
        " a.D_WarrantyEndDate,a.N_WarrantyPeriod,b.T_MachineModel,b.T_Machinenumber, " & _
        " b.T_HostId ,d.t_machinemodelname,a.t_sunreg FROM tbl_Installation_Sun as a,Tbl_installation_OldConfiguration as b, " & _
        " Tbl_installation as c,Tbl_machine_model as d   Where  c.T_ICNo ='" & strConNo & "'  AND " & _
        " c.n_recordid = b.n_recordid AND  a.n_recordid = b.n_recordid AND  " & _
        " a.N_ICConfigNo = b.N_ICConfigNo AND b.T_MachineModel = d.n_recordid  ORDER BY  a.N_ICConfigNo "
    
    Call doSqlSelect(strsql, adrsSun)
    
    If adrsHeader.RecordCount > 0 Then
       adrsHeader.MoveFirst
       
'     .Col = 5
'     .Text = "Product Category"
     
       If adrsHeader("T_CustName") <> "" Then txtCustomerName = adrsHeader("T_CustName")
       If adrsHeader("T_DeptName") <> "" Then txtdept = adrsHeader("T_DeptName")
       If adrsHeader("T_AreaName") <> "" Then txtarea = adrsHeader("T_AreaName")
       If adrsHeader("T_CustCode") <> "" Then lblCustName.Tag = adrsHeader("T_CustCode")
       If adrsHeader("T_DeptCode") <> "" Then lblDept.Tag = adrsHeader("T_DeptCode")
       If adrsHeader("T_AreaCode") <> "" Then lblArea.Tag = adrsHeader("T_AreaCode")
       If adrsHeader("T_ICNo") <> "" Then txtInstno = adrsHeader("T_ICNo")
       If adrsHeader("D_InstallDate") <> "" Then dtpDate = Format(adrsHeader("D_InstallDate"), "dd/MMM/yyyy")
       If adrsHeader("T_OENO") <> "" Then txtoeno = adrsHeader("T_OENO")
       If adrsHeader("D_OEDate") <> "" Then dtpOeDate = Format(adrsHeader("D_OEDate"), "dd/MMM/yyyy")
       If adrsHeader("T_BrOENo") <> "" Then txtbranchOeNo = adrsHeader("T_BrOENo")
       If adrsHeader("D_BrOEDate") <> "" Then dtpBranchOeDate = Format(adrsHeader("D_BrOEDate"), "dd/MMM/yyyy")
       If adrsHeader("T_SLAType") <> "" Then
          If adrsHeader("T_SLAType") = "N" Then cboSlaType.ListIndex = 0
          If adrsHeader("T_SLAType") = "S" Then cboSlaType.ListIndex = 1
       End If
'       If adrsHeader("T_Servicetype") <> "" Then cboCustType = adrsHeader("T_Servicetype")
       If adrsHeader("T_ICSNo") <> "" Then txtOrderValue = adrsHeader("T_ICSNo")
       If adrsHeader("T_Remarks") <> "" Then txtSpecialCommitment = adrsHeader("T_Remarks")
       If adrsHeader("T_PMFrequency") <> "" Then cboPmFrequency = adrsHeader("T_PMFrequency")
       If adrsHeader("T_OriginatingAName") <> "" Then txtOrgLoc = adrsHeader("T_OriginatingAName")
       If adrsHeader("T_SupportingANAme") <> "" Then txtSupLoc = adrsHeader("T_SupportingANAme")
       
       If adrsHeader("T_orgAreaCode") <> "" Then lblOrgLoc.Tag = adrsHeader("T_orgAreaCode")
       If adrsHeader("T_supAreaCode") <> "" Then lblSuppLoc.Tag = adrsHeader("T_supAreaCode")
       If adrsHeader("T_SLARemarks") <> "" Then txtSlaRemarks = adrsHeader("T_SLARemarks")
       If (adrsHeader("T_response") <> "" And adrsHeader("T_response") <> 0) Then cboResponse = adrsHeader("T_response") Else cboResponse.ListIndex = -1
       If (adrsHeader("T_resolution") <> "" And adrsHeader("T_resolution") <> 0) Then cboResolution = adrsHeader("T_resolution") Else cboResolution.ListIndex = -1
       't_pono
       If (adrsHeader("t_pono") <> "") Then txt_POno = adrsHeader("t_pono") Else txt_POno = ""

       If adrsHeader("commiteddate") <> "" Then txtCommitDate = Format(adrsHeader("commiteddate"), "dd/MMM/yyyy")
       If adrsHeader("chdfull") <> "" Then chk_assign.Value = 1 Else chk_assign.Value = 0
    End If
    
    If adrsDtls.RecordCount > 0 Then
       adrsDtls.MoveFirst
        For iLoop = 1 To adrsDtls.RecordCount
            With msfEntryDtl
                 .Rows = msfEntryDtl.Rows + 1
'                 .TextMatrix(iLoop, 0) = iLoop
                 
                 If adrsDtls("N_ICConfigNo") <> "" Then msfEntryDtl.TextMatrix(iLoop, 0) = adrsDtls("N_ICConfigNo")
                 If adrsDtls("n_recordid") <> "" Then txtInstno.Tag = adrsDtls("n_recordid")
                 If adrsDtls("T_AreaName") <> "" Then msfEntryDtl.TextMatrix(iLoop, 2) = adrsDtls("T_AreaName")
                 If adrsDtls("T_DeptName") <> "" Then msfEntryDtl.TextMatrix(iLoop, 3) = adrsDtls("T_DeptName")
                 If adrsDtls("T_Address") <> "" Then msfEntryDtl.TextMatrix(iLoop, 4) = adrsDtls("T_Address")
                 
                 If adrsDtls("t_flag") <> "" Then
                    If adrsDtls("t_flag") = "M" Then msfEntryDtl.TextMatrix(iLoop, 5) = cboProdDtlCat.List(0)
                    If adrsDtls("t_flag") = "P" Then msfEntryDtl.TextMatrix(iLoop, 5) = cboProdDtlCat.List(1)
                    If adrsDtls("t_flag") = "S" Then msfEntryDtl.TextMatrix(iLoop, 5) = cboProdDtlCat.List(2)
                    If adrsDtls("t_flag") = "N" Then msfEntryDtl.TextMatrix(iLoop, 5) = cboProdDtlCat.List(3)
                 End If
                 If adrsDtls("t_mtype") <> "" Then msfEntryDtl.TextMatrix(iLoop, 6) = adrsDtls("t_mtype")
                 If adrsDtls("t_vendorname") <> "" Then msfEntryDtl.TextMatrix(iLoop, 7) = adrsDtls("t_vendorname")
                 If adrsDtls("T_machinemodelname") <> "" Then msfEntryDtl.TextMatrix(iLoop, 8) = adrsDtls("T_machinemodelname")
                 If adrsDtls("T_ConfigDetails") <> "" Then msfEntryDtl.TextMatrix(iLoop, 9) = adrsDtls("T_ConfigDetails")
                 If adrsDtls("T_MachineNumber") <> "" Then msfEntryDtl.TextMatrix(iLoop, 10) = adrsDtls("T_MachineNumber")
                 If adrsDtls("T_HostId") <> "" Then msfEntryDtl.TextMatrix(iLoop, 26) = adrsDtls("T_HostId")
                 
                 If adrsDtls("N_Saleprice") <> "" Then msfEntryDtl.TextMatrix(iLoop, 11) = adrsDtls("N_Saleprice")
                 If adrsDtls("N_AMCValue") <> "" Then msfEntryDtl.TextMatrix(iLoop, 12) = adrsDtls("N_AMCValue")
                 
                 If adrsDtls("T_DollarFlag") <> "" Then
                   ' If adrsDtls("T_DollarFlag") = "Y" Then msfEntryDtl.TextMatrix(iLoop, 13) = cboChangeDollarOrder.List(0)
                    'If adrsDtls("T_DollarFlag") = "N" Then msfEntryDtl.TextMatrix(iLoop, 13) = cboChangeDollarOrder.List(1)
                 End If
                 
                 If adrsDtls("T_WarrantyType") <> "" Then
                   ' If adrsDtls("T_WarrantyType") = "ON" Then msfEntryDtl.TextMatrix(iLoop, 14) = cboChangeCarryIn.List(0)
                    'If adrsDtls("T_WarrantyType") = "CA" Then msfEntryDtl.TextMatrix(iLoop, 14) = cboChangeCarryIn.List(1)
                 End If
                 If adrsDtls("T_OlsrRefNo") <> "" Then msfEntryDtl.TextMatrix(iLoop, 15) = adrsDtls("T_OlsrRefNo")
                 If adrsDtls("T_InvNo") <> "" Then msfEntryDtl.TextMatrix(iLoop, 16) = adrsDtls("T_InvNo")
                 If adrsDtls("T_LocalPurchase") <> "" Then
                    'If adrsDtls("T_LocalPurchase") = "Y" Then msfEntryDtl.TextMatrix(iLoop, 17) = cboLocalPurchase.List(0)
                    'If adrsDtls("T_LocalPurchase") = "N" Then msfEntryDtl.TextMatrix(iLoop, 17) = cboLocalPurchase.List(1)
                 End If
                 If adrsDtls("T_DespatchedDt") <> "" Then msfEntryDtl.TextMatrix(iLoop, 18) = Format(adrsDtls("T_DespatchedDt"), "dd/MMM/yyyy")
                 If adrsDtls("T_DespatchedAName") <> "" Then msfEntryDtl.TextMatrix(iLoop, 19) = adrsDtls("T_DespatchedAName")
                 If adrsDtls("D_WarrantyStDate") <> "" Then msfEntryDtl.TextMatrix(iLoop, 20) = Format(adrsDtls("D_WarrantyStDate"), "dd/MMM/yyyy")
                 If adrsDtls("N_WarrantyPeriod") <> "" Then msfEntryDtl.TextMatrix(iLoop, 21) = adrsDtls("N_WarrantyPeriod")
                 If adrsDtls("D_WarrantyEndDate") <> "" Then msfEntryDtl.TextMatrix(iLoop, 22) = Format(adrsDtls("D_WarrantyEndDate"), "dd/MMM/yyyy")
                 If adrsDtls("insFlag") <> "" Then
                    If adrsDtls("insFlag") = "I" Then msfEntryDtl.TextMatrix(iLoop, 23) = cboInst.List(0)
                    If adrsDtls("insFlag") = "R" Then msfEntryDtl.TextMatrix(iLoop, 23) = cboInst.List(1)
                    If adrsDtls("insFlag") = "U" Then msfEntryDtl.TextMatrix(iLoop, 23) = cboInst.List(2)
                    If adrsDtls("insFlag") = "C" Then msfEntryDtl.TextMatrix(iLoop, 23) = cboInst.List(3)
                 End If
                 If adrsDtls("T_AreaCode") <> "" Then msfEntryDtl.TextMatrix(iLoop, 24) = adrsDtls("T_AreaCode")
                 If adrsDtls("T_DeptCode") <> "" Then msfEntryDtl.TextMatrix(iLoop, 25) = adrsDtls("T_DeptCode")
                 
                 If adrsDtls("t_machinemodel") <> "" Then msfEntryDtl.TextMatrix(iLoop, 27) = adrsDtls("t_machinemodel")
                 If adrsDtls("T_Remarks") <> "" Then msfEntryDtl.TextMatrix(iLoop, 28) = adrsDtls("T_Remarks")
                 If adrsDtls("t_servicepack") <> "" Then msfEntryDtl.TextMatrix(iLoop, 29) = Trim(adrsDtls("t_servicepack"))
                 If adrsDtls("t_conver") <> "" Then msfEntryDtl.TextMatrix(iLoop, 30) = Trim(adrsDtls("t_conver"))
                 If adrsDtls("divi") <> "" Then msfEntryDtl.TextMatrix(iLoop, 31) = Trim(adrsDtls("divi"))
                 If adrsDtls("t_conper") <> "" Then msfEntryDtl.TextMatrix(iLoop, 32) = Trim(adrsDtls("t_conper"))
                 If adrsDtls("t_phno") <> "" Then msfEntryDtl.TextMatrix(iLoop, 33) = Trim(adrsDtls("t_phno"))
                 'T_InsFlag
                  If adrsDtls("f_backline") <> "" Then
                  If adrsDtls("f_backline") = "Y" Then msfEntryDtl.TextMatrix(iLoop, 34) = "Yes"
                  If adrsDtls("f_backline") = "N" Then msfEntryDtl.TextMatrix(iLoop, 34) = "No"
                  End If
                  If adrsDtls("t_oemvendor") <> "" Then msfEntryDtl.TextMatrix(iLoop, 35) = Trim(adrsDtls("t_oemvendor"))
                 If adrsDtls("t_servicepack") <> "" Then msfEntryDtl.TextMatrix(iLoop, 36) = Trim(adrsDtls("t_servicepack"))
                 If adrsDtls("d_SPEDt") <> "" Then msfEntryDtl.TextMatrix(iLoop, 37) = Format(adrsDtls("d_SPEDt"), "dd/MMM/yyyy")
                  If adrsDtls("d_edd") <> "" Then msfEntryDtl.TextMatrix(iLoop, 38) = Format(adrsDtls("d_edd"), "dd/MMM/yyyy")
                If adrsDtls("chdflg") <> "" Then msfEntryDtl.TextMatrix(iLoop, 39) = Trim(adrsDtls("chdflg"))
                If adrsDtls("T_InvDt") <> "" Then msfEntryDtl.TextMatrix(iLoop, 40) = Trim(adrsDtls("T_InvDt"))
                 .row = iLoop
                 .Col = 1
'                 Set msfEntryDtl.CellPicture = LoadPicture(App.Path & "\PIC\Help.bmp")
                 Set msfEntryDtl.CellPicture = mdifrmCSMS.imlClaspAction.ListImages("HelpDtl").Picture
                 adrsDtls.MoveNext
            End With
        Next iLoop
    End If
    
    If adrsSun.RecordCount > 0 Then
       adrsSun.MoveFirst
       With msfSundtls
            For iLoop = 1 To adrsSun.RecordCount
               .Rows = .Rows + 1
               If adrsSun("N_ICConfigNo") <> "" Then .TextMatrix(iLoop, 1) = adrsSun("N_ICConfigNo")  ' Sr No Corr First Dtls
               If adrsSun("T_MachineModelname") <> "" Then .TextMatrix(iLoop, 2) = iLoop
               If adrsSun("T_MachineModelname") <> "" Then .TextMatrix(iLoop, 3) = adrsSun("T_MachineModelname")      ' Model
               If adrsSun("T_Machinenumber") <> "" Then .TextMatrix(iLoop, 4) = adrsSun("T_Machinenumber")        ' M/C No
               If adrsSun("T_HostId") <> "" Then .TextMatrix(iLoop, 5) = adrsSun("T_HostId")      ' Host Id
               If adrsSun("T_ServiceType") <> "" Then .TextMatrix(iLoop, 6) = adrsSun("T_ServiceType")  ' Service Type
               If adrsSun("D_WarrantyStDate") <> "" Then .TextMatrix(iLoop, 7) = Format(adrsSun("D_WarrantyStDate"), "dd/MMM/yyyy") ' Warr St Date
               If adrsSun("N_WarrantyPeriod") <> "" Then .TextMatrix(iLoop, 8) = adrsSun("N_WarrantyPeriod") ' No Of Months
               If adrsSun("D_WarrantyEndDate") <> "" Then .TextMatrix(iLoop, 9) = Format(adrsSun("D_WarrantyEndDate"), "dd/MMM/yyyy") ' Warr End Date
               If adrsSun("t_sunreg") <> "" Then .TextMatrix(iLoop, 10) = adrsSun("T_sunreg") ' Reg With SUN

               adrsSun.MoveNext
            Next iLoop
       End With
    End If

Set adrsHeader = Nothing
Set adrsDtls = Nothing
Set adrsDept = Nothing
Set adrsSun = Nothing
End Function


Private Sub cmdCancel_Click()
    fraInstallation.Visible = False
    msfEntryDtl.Rows = 1
    msfSundtls.Rows = 1
    If strMode = "VIEW" Then Call doUnlockme
End Sub

Private Sub cmdChangeCancel_Click()
    Call doUnlockfrm(Me)
    fraModify.Visible = False
    Call doClearDtlCntrls
End Sub

Private Sub cmdChangeOk_Click()
    If getformValidate(Me, txtInstAddress, cboProdDtlCat, txtPrdTyp, txtPrdMak, txtPrdMdl) = False Then Exit Sub
    
    If Trim(txtDespatchedOn) <> "" Then
       If Trim(txtDespatchedLoc) = "" Then
          Call doMsgDisplay("ASSL2025", "Despatched Location")
          If txtDespatchedLoc.Enabled = True Then txtDespatchedLoc.SetFocus
          Exit Sub
       End If
    End If
    
    If Trim(txtDespatchedLoc) <> "" Then
       If Trim(txtDespatchedOn) = "" Then
          Call doMsgDisplay("ASSL2025", "Despatched Date")
          If txtDespatchedOn.Enabled = True Then txtDespatchedOn.SetFocus
          Exit Sub
       End If
    End If
'    If Trim(txtWarrStDate) <> "" Then
'       If Trim(txtMonths) = "" Or Val(txtMonths) = 0 Then
'          Call doMsgDisplay("ASSL2025", "No Of Months")
'          If txtMonths.Enabled = True Then txtMonths.SetFocus
'          Exit Sub
'       End If
'    End If
    
    If getformValidate(Me, txtQuantity, cboInst) = False Then Exit Sub
If Trim(txtMachineNumber) <> "" Then
If mod_machine <> txtMachineNumber Then
Dim chkmno As New ADODB.Recordset
If chkmno.State = 1 Then
chkmno.Close
End If
chkmno.Open "select count(*) from tbl_installation_oldconfiguration where t_machinenumber='" & Trim(txtMachineNumber) & "'", adcnDb, adOpenKeyset
If chkmno(0) > 0 Then
MsgBox "Machine No Already Exist!", vbInformation, "CSMS"
txtMachineNumber.SetFocus
Exit Sub
End If
End If
End If
   
       If cbo_backln1.ListIndex = 0 Then
'         If Len(txtMachineNumber) = 0 Then
'         MsgBox ("Please Enter Machine Number")
'         txtMachineNumber.SetFocus
'         Exit Sub
'         End If
         If Len(txt_oemvendor1) = 0 Then
         MsgBox ("Please Select OEM/Vendor Name")
         Call doSelMake(True, txt_oemvendor1)
         Exit Sub
         End If
         End If

    Call doModifyFlex
    Call doUnlockfrm(Me)
    Call doClearDtlCntrls
    fraModify.Visible = False
    
    If strMode = "MODIFY" Then
       If doDbup = True Then
       mod_machine = ""
          'Call doMsgDisplay("ASSL2015", "Updated")
          'Call doLoadData("ServerDate")
       End If
       End If
    
End Sub

Private Function doClearDtlCntrls()
    txtCstArea = ""
    txtCstArea = ""
    txtPrdMdl = ""
   ' txtChangeAmcValue = ""
   ' txtChangeOlsrRefNo = ""
    txtDespatchedOn = ""
    txtWarrStDate = ""
    cboInst.ListIndex = -1
   ' txtCstDept = ""
    txtPrdTyp = ""
    txtConfiguration = ""
    'cboChangeDollarOrder.ListIndex = -1
    txtInvoiceNo = ""
    txtDespatchedLoc = ""
    txtMonths = ""
    txtInstAddress = ""
    txtPrdMak = ""
    txtChangeSalePrice = ""
    'cboChangeCarryIn.ListIndex = -1
   ' cboLocalPurchase.ListIndex = -1
    txtMachineNumber = ""
    txtWarrantyEndDt = ""
    txtQuantity = ""
    cbo_backln1 = ""
          txt_oemvendor1 = ""
         txtServicePack = ""
        txt_SPEDt1 = ""
   

End Function

Private Function doModifyFlex()
Dim iLoop As Integer

    With msfEntryDtl
    'MsgBox .Row
         iLoop = .row
         .TextMatrix(iLoop, 2) = txtCstArea
        ' .TextMatrix(iLoop, 3) = txtCstDept
         .TextMatrix(iLoop, 4) = txtInstAddress
         .TextMatrix(iLoop, 5) = cboProdDtlCat
         .TextMatrix(iLoop, 6) = txtPrdTyp
         .TextMatrix(iLoop, 7) = txtPrdMak
         .TextMatrix(iLoop, 8) = txtPrdMdl
         .TextMatrix(iLoop, 9) = txtConfiguration
         .TextMatrix(iLoop, 10) = txtMachineNumber
         .TextMatrix(iLoop, 11) = txtChangeSalePrice
         '.TextMatrix(iLoop, 12) = txtChangeAmcValue
         '.TextMatrix(iLoop, 13) = cboChangeDollarOrder
         '.TextMatrix(iLoop, 14) = cboChangeCarryIn
         '.TextMatrix(iLoop, 15) = txtChangeOlsrRefNo
         .TextMatrix(iLoop, 16) = txtInvoiceNo
         '.TextMatrix(iLoop, 17) = cboLocalPurchase
         .TextMatrix(iLoop, 18) = txtDespatchedOn
         .TextMatrix(iLoop, 19) = txtDespatchedLoc
         
         .TextMatrix(iLoop, 20) = txtWarrStDate
         .TextMatrix(iLoop, 21) = txtMonths
         .TextMatrix(iLoop, 22) = txtWarrantyEndDt
         .TextMatrix(iLoop, 23) = cboInst
         
         .TextMatrix(iLoop, 24) = lblCstArea.Tag
         '.TextMatrix(iLoop, 25) = lblCstDept.Tag
         .TextMatrix(iLoop, 27) = lblModel2.Tag
         .TextMatrix(iLoop, 28) = Trim(txtDtlReason)
         .TextMatrix(iLoop, 29) = Trim(txtServicePack)
         .TextMatrix(iLoop, 30) = Trim(txtServicePack.Tag)
         If Option1.Value = True Then
         .TextMatrix(iLoop, 31) = "GSD"
         ElseIf Option2.Value = True Then
         .TextMatrix(iLoop, 31) = "ESD"
         End If
         .TextMatrix(iLoop, 32) = Trim(txtconper)
         .TextMatrix(iLoop, 33) = Trim(txtphno)
         .TextMatrix(iLoop, 34) = cbo_backln1
         .TextMatrix(iLoop, 35) = txt_oemvendor1
         .TextMatrix(iLoop, 36) = txtServicePack
         .TextMatrix(iLoop, 37) = Format(txt_SPEDt1, "dd/MMM/yyyy")
         .TextMatrix(iLoop, 38) = Format(dtEDD1, "dd/MMM/yyyy")
         .TextMatrix(iLoop, 39) = drp_chd1.Text
         .TextMatrix(iLoop, 40) = dtInvoice.Text
         
    End With
End Function

Private Sub cmdDespatched_Click()
    mnvDtls.Value = Now
    mnvDtls.Visible = True
        strDateDtlFlag = "DespatchDtl"
End Sub

Private Sub cmdDespatcheddDt_Click()
'    mnvDate.Top = txtDespatchedDt.Top - txtDespatchedDt.Height
'    mnvDate.Left = txtDespatchedDt.Left
mnvDate.Value = Now
    mnvDate.Visible = True
    strDateFlag = "Despatch"
End Sub

Private Sub cmddtEDD_Click()
mnvDate.Value = Now
    mnvDate.Visible = True
    strDateFlag = "EDD"
End Sub

Private Sub cmddtEDD1_Click()
 mnvDtls.Value = Now
    mnvDtls.Visible = True
        strDateDtlFlag = "EDDDtl"
End Sub

Private Sub cmdEDD2_Click()
 mnvSun.Value = Now
    mnvSun.Visible = True
    strDateFlag = "SunEDD"
End Sub

Private Sub cmdGo_Click(Index As Integer)
    Select Case Index
           Case 0
                Call doLoadData
           Case 1
                Call doCleartext
    End Select
End Sub

Private Function doCleartext()
    txtCustomer(0) = ""
    txtCustomer(1) = ""
    txtCustomer(2) = ""
    txtCustomer(3) = ""
End Function

Private Sub cmdInsert_Click()
    Call dofrmPosition(frmNewCustomer, "MN103")
End Sub

Private Sub cmdInstStDate_Click()
mnvDate.Value = Now
    strDateFlag = "InstDate"
    mnvDate.Visible = True
End Sub

Private Sub cmdInv_Click()
  mnvDtls.Value = Now
    mnvDtls.Visible = True
        strDateDtlFlag = "InvDtl"
End Sub

Private Sub cmdinvoice_ins_Click()
mnvDate.Value = Now
    mnvDate.Visible = True
        strDateFlag = "InvDt2"
End Sub

Private Sub cmdinvoice_sun_Click()
mnvSun.Value = Now
    mnvSun.Visible = True
        strDateFlag = "Invsun"
End Sub

Private Sub cmdok_Click()
Dim iLoop As Integer
Dim jLoop As Integer
txtaddrsearch = ""
    If getformValidate(Me, txtCustomerName, txtoeno, txtbranchOeNo, txtOrgLoc, txtSupLoc, txtOrderValue) = False Then
       SSTInst.Tab = 0
       Exit Sub
    End If
    If msfEntryDtl.Rows = 1 Then
       Call doMsgDisplay("ASSL9999", "Enter The Machine Details")
       SSTInst.Tab = 1
       Exit Sub
    End If
    
    
'''For iLoop = 1 To msfEntryDtl.Rows - 1
'''If Trim(msfEntryDtl.TextMatrix(iLoop, 10)) = "" Then
'''MsgBox "Machine No is Empty in Machine Details!", vbCritical, "CSMS"
'''SSTInst.Tab = 1
'''Exit Sub
'''End If
'''Next iLoop

'100: Next iLoop
    
    
    If strMode = "INSERT" Then
    Dim adrsOE As New ADODB.Recordset
Dim strsql As String
Dim flg As Integer

   
    
   Dim Y As Integer
'       If isExists("Tbl_installation", "T_OENO", txtoeno, , False) Then
'       Y = MsgBox("OE No Already Exists Do you want to save or not?", vbYesNo)
'       If Y = 7 Then
''          Call doMsgDisplay("ASSL9999", "OE No Already Exist")
'          If txtoeno.Enabled = True Then
'          SSTInst.Tab = 0
'          txtoeno.SetFocus
'          End If
'          Exit Sub
'        End If
'       End If
Dim s As Integer
       s = MsgBox("Do You Want to Continue with Same I Note?", vbYesNo)
       If s = 6 Then
       If doDbInsert = True Then
          Call doMsgDisplay("ASSL2015", "Inserted")
          'Call doLoadData("ServerDate")
          strMode = "MODIFY"
          Exit Sub
       Else
         strsql = "select * from tbl_installation where T_OENO = '" & Trim(txtoeno) & "'  and T_supAreaCode = '" & Trim(lblSuppLoc.Tag) & "' "
   Call doSqlSelect(strsql, adrsOE)
   If adrsOE.RecordCount > 0 Then
   flg = MsgBox("The OE No" & Trim(txtoeno) & " Already exists for the supporting Location " & txtSupLoc & " Do you want to Save", vbYesNo)
   If flg = 7 Then
   If txtoeno.Enabled = True Then
          SSTInst.Tab = 0
          txtoeno.SetFocus
   End If
   Exit Sub

   End If
   End If
          Exit Sub
       End If
       Exit Sub
       End If
       Y = MsgBox("Do You Want to Continue with Same OE?", vbYesNo)
       If Y = 6 Then
       If doDbInsert = True Then
          Call doMsgDisplay("ASSL2015", "Inserted")
          'Call doLoadData("ServerDate")
          
       Else
          Exit Sub
       End If
        Exit Sub
       End If
      
       If doDbInsert = True Then
          Call doMsgDisplay("ASSL2015", "Inserted")
          Call doLoadData("ServerDate")
       Else
          Exit Sub
       End If
    ElseIf strMode = "MODIFY" Then
'       If isExists("Tbl_installation", "T_OENO", txtOeNo, " And  n_recordid <> " & Val(txtInstno.Tag) & " ", False) Then
'          Call doMsgDisplay("ASSL9999", "OE No Already Exist")
'          If txtOeNo.Enabled = True Then txtOeNo.SetFocus
'          Exit Sub
'       End If
Dim m As Integer
       m = MsgBox("Do You Want to Continue with Same I Note?", vbYesNo)
       If m = 6 Then
       If doDbInsert = True Then
          Call doMsgDisplay("ASSL2015", "Updated")
          'Call doLoadData("ServerDate")
          strMode = "MODIFY"
         Exit Sub
       Else
          Exit Sub
       End If
       Else
        If doDbInsert = True Then
              Call doMsgDisplay("ASSL2015", "Updated")
            Call doLoadData("ServerDate")
           ' Unload Me
             'Exit Sub
       Else
          Exit Sub
       End If
      ' Exit Sub
       End If
'       If doDbInsert = True Then
'          Call doMsgDisplay("ASSL2015", "Updated")
'          Call doLoadData("ServerDate")
'       Else
'          Exit Sub
'       End If
    End If
    

    fraInstallation.Visible = False
    msfEntryDtl.Rows = 1
    msfSundtls.Rows = 1
    'lvwInstallation.ListItems.Clear
    If strMode = "VIEW" Then Call doUnlockme
End Sub

Private Sub Command1_Click()

End Sub

Private Sub cmdSPEDate_Click()
  strDateFlag = "InstDate"
    mnvDate.Visible = True
End Sub

Private Sub cmdSPEDt_Click()
 strDateFlag = "SPEDate"
    mnvDate.Visible = True
End Sub

Private Sub cmdSPEDt1_Click()
mnvDtls.Visible = True
    strDateDtlFlag = "SPEDtl"
End Sub

Private Sub cmdSPEDt2_Click()
 strDateFlag = "SunSPEDt"
    mnvSun.Visible = True
End Sub

Private Sub imgHelpOemMake_Click()
Call doSelMake(True, txt_oemvendor)
End Sub

Private Sub imgHelpOemMake1_Click()
Call doSelMake(True, txt_oemvendor1)
End Sub

Private Sub imgHelpOemMake2_Click()
Call doSelMake(True, txt_oemvendor2)
End Sub

Private Sub txtaddrsearch_Change()
Dim adrsDtls As New ADODB.Recordset
Dim strConNo As String
Dim strsql As String
Dim iLoop As Integer
If strMode <> "INSERT" Then
doGridEntrySet
    strConNo = lvwInstallation.SelectedItem.SubItems(4)

strsql = " Select a.d_edd,a.f_backline ,a.t_oemvendor,a.t_servicepack,a.d_SPEDt,a.divi,a.t_conper,a.t_phno,a.t_conver,e.T_ICNo,a.N_ICConfigNo,a.n_recordid,a.t_machinemodel,d.T_MachineModelname,a.T_Machinenumber," & _
        " a.T_HostId,a.T_ConfigDetails,a.T_OriginatingAName,a.T_SupportingANAme,a.T_Address,a.N_WarrantyPeriod, " & _
        " a.T_AreaCode,a.T_DeptCode,a.D_WarrantyStDate,a.D_WarrantyEndDate,a.T_InsFlag," & _
        " a.T_OlsrFlag,a.N_Saleprice,a.N_AMCValue,a.T_DollarFlag,a.T_OlsrRefNo,a.T_WarrantyType," & _
        " a.T_LocalPurchase,a.T_Despatched,a.T_DespatchedDt,a.T_DespatchedAName,a.T_InvNo,a.T_Remarks,a.t_servicepack," & _
        " a.T_DeliveredDt,a.T_Flag as insFlag,b.T_AreaName,c.T_DeptName,d.t_mtype,d.t_vendorname,d.t_flag  FROM   " & _
        " Tbl_installation_OldConfiguration as a,tbl_CustArea as b,tbl_CustDept as c," & _
        " Tbl_machine_model as d,Tbl_installation as e Where e.T_ICNo ='" & strConNo & "'  AND " & _
        " a.n_recordid = e.n_recordid AND a.T_AreaCode = b.T_AreaCode  AND " & _
        " a.T_DeptCode = c.T_DeptCode AND a.T_MachineModel = d.n_recordid  " & _
        "  "
        
        If Trim(txtaddrsearch) <> "" Then strsql = strsql & " AND  a.T_Address like '%" & Trim(txtaddrsearch) & "%' "
        
    strsql = strsql & " UNION  "
    strsql = strsql & " Select a.d_edd,a.f_backline ,a.t_oemvendor,a.t_servicepack,a.d_SPEDt,a.divi,a.t_conper,a.t_phno,a.t_conver,e.T_ICNo,a.N_ICConfigNo,a.n_recordid,a.t_machinemodel,d.T_MachineModelname,a.T_Machinenumber," & _
        " a.T_HostId,a.T_ConfigDetails,a.T_OriginatingAName,a.T_SupportingANAme,a.T_Address,a.N_WarrantyPeriod, " & _
        " a.T_AreaCode,a.T_DeptCode,a.D_WarrantyStDate,a.D_WarrantyEndDate,a.T_InsFlag," & _
        " a.T_OlsrFlag,a.N_Saleprice,a.N_AMCValue,a.T_DollarFlag,a.T_OlsrRefNo,a.T_WarrantyType," & _
        " a.T_LocalPurchase,a.T_Despatched,a.T_DespatchedDt,a.T_DespatchedAName,a.T_InvNo,a.T_Remarks,a.t_servicepack," & _
        " a.T_DeliveredDt,a.T_Flag as insFlag,'' as T_AreaName,c.T_DeptName,d.t_mtype,d.t_vendorname,d.t_flag  FROM   " & _
        " Tbl_installation_OldConfiguration as a,tbl_CustDept as c," & _
        " Tbl_machine_model as d,Tbl_installation as e Where e.T_ICNo ='" & strConNo & "'  AND " & _
        " a.n_recordid = e.n_recordid AND (a.T_AreaCode is null  OR a.T_AreaCode ='')  AND " & _
        " a.T_DeptCode = c.T_DeptCode AND a.T_MachineModel = d.n_recordid  " & _
        " "
        
        If Trim(txtaddrsearch) <> "" Then strsql = strsql & " AND  a.T_Address like '%" & Trim(txtaddrsearch) & "%' "
        
        
    strsql = strsql & " UNION  "
    strsql = strsql & " Select a.d_edd,a.f_backline ,a.t_oemvendor,a.t_servicepack,a.d_SPEDt,a.divi,a.t_conper,a.t_phno,a.t_conver,e.T_ICNo,a.N_ICConfigNo,a.n_recordid,a.t_machinemodel,d.T_MachineModelname,a.T_Machinenumber," & _
        " a.T_HostId,a.T_ConfigDetails,a.T_OriginatingAName,a.T_SupportingANAme,a.T_Address,a.N_WarrantyPeriod, " & _
        " a.T_AreaCode,a.T_DeptCode,a.D_WarrantyStDate,a.D_WarrantyEndDate,a.T_InsFlag," & _
        " a.T_OlsrFlag,a.N_Saleprice,a.N_AMCValue,a.T_DollarFlag,a.T_OlsrRefNo,a.T_WarrantyType," & _
        " a.T_LocalPurchase,a.T_Despatched,a.T_DespatchedDt,a.T_DespatchedAName,a.T_InvNo,a.T_Remarks,a.t_servicepack," & _
        " a.T_DeliveredDt,a.T_Flag as insFlag,b.T_AreaName,'' as T_DeptName,d.t_mtype,d.t_vendorname,d.t_flag  FROM   " & _
        " Tbl_installation_OldConfiguration as a,tbl_CustArea as b," & _
        " Tbl_machine_model as d,Tbl_installation as e Where e.T_ICNo ='" & strConNo & "'  AND " & _
        " a.n_recordid = e.n_recordid AND a.T_AreaCode = b.T_AreaCode  AND " & _
        " (a.T_DeptCode is null OR a.T_DeptCode='') AND a.T_MachineModel = d.n_recordid  " & _
        "  "
        
If Trim(txtaddrsearch) <> "" Then strsql = strsql & " AND  a.T_Address like '%" & Trim(txtaddrsearch) & "%' "
        
    strsql = strsql & " UNION  "
    strsql = strsql & " Select a.d_edd,a.f_backline ,a.t_oemvendor,a.t_servicepack,a.d_SPEDt,a.divi,a.t_conper,a.t_phno,a.t_conver,e.T_ICNo,a.N_ICConfigNo,a.n_recordid,a.t_machinemodel,d.T_MachineModelname,a.T_Machinenumber," & _
        " a.T_HostId,a.T_ConfigDetails,a.T_OriginatingAName,a.T_SupportingANAme,a.T_Address,a.N_WarrantyPeriod, " & _
        " a.T_AreaCode,a.T_DeptCode,a.D_WarrantyStDate,a.D_WarrantyEndDate,a.T_InsFlag," & _
        " a.T_OlsrFlag,a.N_Saleprice,a.N_AMCValue,a.T_DollarFlag,a.T_OlsrRefNo,a.T_WarrantyType," & _
        " a.T_LocalPurchase,a.T_Despatched,a.T_DespatchedDt,a.T_DespatchedAName,a.T_InvNo,a.T_Remarks,a.t_servicepack," & _
        " a.T_DeliveredDt,a.T_Flag as insFlag,'' as T_AreaName,'' as T_DeptName,d.t_mtype,d.t_vendorname,d.t_flag  FROM   " & _
        " Tbl_installation_OldConfiguration as a," & _
        " Tbl_machine_model as d,Tbl_installation as e Where e.T_ICNo ='" & strConNo & "'  AND " & _
        " a.n_recordid = e.n_recordid AND (a.T_AreaCode is null OR a.T_AreaCode ='')  AND " & _
        " (a.T_DeptCode is null OR a.T_DeptCode='') AND a.T_MachineModel = d.n_recordid  "

If Trim(txtaddrsearch) <> "" Then strsql = strsql & " AND  a.T_Address like '%" & Trim(txtaddrsearch) & "%'  ORDER BY  a.N_ICConfigNo  "
        

    
    Call doSqlSelect(strsql, adrsDtls)
    
    
    If adrsDtls.RecordCount > 0 Then
       adrsDtls.MoveFirst
        For iLoop = 1 To adrsDtls.RecordCount
            With msfEntryDtl
                 .Rows = msfEntryDtl.Rows + 1
'                 .TextMatrix(iLoop, 0) = iLoop
                 
                 If adrsDtls("N_ICConfigNo") <> "" Then msfEntryDtl.TextMatrix(iLoop, 0) = adrsDtls("N_ICConfigNo")
                 If adrsDtls("n_recordid") <> "" Then txtInstno.Tag = adrsDtls("n_recordid")
                 If adrsDtls("T_AreaName") <> "" Then msfEntryDtl.TextMatrix(iLoop, 2) = adrsDtls("T_AreaName")
                 If adrsDtls("T_DeptName") <> "" Then msfEntryDtl.TextMatrix(iLoop, 3) = adrsDtls("T_DeptName")
                 If adrsDtls("T_Address") <> "" Then msfEntryDtl.TextMatrix(iLoop, 4) = adrsDtls("T_Address")
                 
                 If adrsDtls("t_flag") <> "" Then
                    If adrsDtls("t_flag") = "M" Then msfEntryDtl.TextMatrix(iLoop, 5) = cboProdDtlCat.List(0)
                    If adrsDtls("t_flag") = "P" Then msfEntryDtl.TextMatrix(iLoop, 5) = cboProdDtlCat.List(1)
                    If adrsDtls("t_flag") = "S" Then msfEntryDtl.TextMatrix(iLoop, 5) = cboProdDtlCat.List(2)
                    If adrsDtls("t_flag") = "N" Then msfEntryDtl.TextMatrix(iLoop, 5) = cboProdDtlCat.List(3)
                 End If
                 If adrsDtls("t_mtype") <> "" Then msfEntryDtl.TextMatrix(iLoop, 6) = adrsDtls("t_mtype")
                 If adrsDtls("t_vendorname") <> "" Then msfEntryDtl.TextMatrix(iLoop, 7) = adrsDtls("t_vendorname")
                 If adrsDtls("T_machinemodelname") <> "" Then msfEntryDtl.TextMatrix(iLoop, 8) = adrsDtls("T_machinemodelname")
                 If adrsDtls("T_ConfigDetails") <> "" Then msfEntryDtl.TextMatrix(iLoop, 9) = adrsDtls("T_ConfigDetails")
                 If adrsDtls("T_MachineNumber") <> "" Then msfEntryDtl.TextMatrix(iLoop, 10) = adrsDtls("T_MachineNumber")
                 If adrsDtls("T_HostId") <> "" Then msfEntryDtl.TextMatrix(iLoop, 26) = adrsDtls("T_HostId")
                 
                 If adrsDtls("N_Saleprice") <> "" Then msfEntryDtl.TextMatrix(iLoop, 11) = adrsDtls("N_Saleprice")
                 If adrsDtls("N_AMCValue") <> "" Then msfEntryDtl.TextMatrix(iLoop, 12) = adrsDtls("N_AMCValue")
                 
                 If adrsDtls("T_DollarFlag") <> "" Then
                    'If adrsDtls("T_DollarFlag") = "Y" Then msfEntryDtl.TextMatrix(iLoop, 13) = cboChangeDollarOrder.List(0)
                    'If adrsDtls("T_DollarFlag") = "N" Then msfEntryDtl.TextMatrix(iLoop, 13) = cboChangeDollarOrder.List(1)
                 End If
                 
                 If adrsDtls("T_WarrantyType") <> "" Then
                   ' If adrsDtls("T_WarrantyType") = "ON" Then msfEntryDtl.TextMatrix(iLoop, 14) = cboChangeCarryIn.List(0)
                    'If adrsDtls("T_WarrantyType") = "CA" Then msfEntryDtl.TextMatrix(iLoop, 14) = cboChangeCarryIn.List(1)
                 End If
                 If adrsDtls("T_OlsrRefNo") <> "" Then msfEntryDtl.TextMatrix(iLoop, 15) = adrsDtls("T_OlsrRefNo")
                 If adrsDtls("T_InvNo") <> "" Then msfEntryDtl.TextMatrix(iLoop, 16) = adrsDtls("T_InvNo")
                 If adrsDtls("T_LocalPurchase") <> "" Then
                    'If adrsDtls("T_LocalPurchase") = "Y" Then msfEntryDtl.TextMatrix(iLoop, 17) = cboLocalPurchase.List(0)
                    'If adrsDtls("T_LocalPurchase") = "N" Then msfEntryDtl.TextMatrix(iLoop, 17) = cboLocalPurchase.List(1)
                 End If
                 If adrsDtls("T_DespatchedDt") <> "" Then msfEntryDtl.TextMatrix(iLoop, 18) = Format(adrsDtls("T_DespatchedDt"), "dd/MMM/yyyy")
                 If adrsDtls("T_DespatchedAName") <> "" Then msfEntryDtl.TextMatrix(iLoop, 19) = adrsDtls("T_DespatchedAName")
                 If adrsDtls("D_WarrantyStDate") <> "" Then msfEntryDtl.TextMatrix(iLoop, 20) = Format(adrsDtls("D_WarrantyStDate"), "dd/MMM/yyyy")
                 If adrsDtls("N_WarrantyPeriod") <> "" Then msfEntryDtl.TextMatrix(iLoop, 21) = adrsDtls("N_WarrantyPeriod")
                 If adrsDtls("D_WarrantyEndDate") <> "" Then msfEntryDtl.TextMatrix(iLoop, 22) = Format(adrsDtls("D_WarrantyEndDate"), "dd/MMM/yyyy")
                 If adrsDtls("insFlag") <> "" Then
                    If adrsDtls("insFlag") = "I" Then msfEntryDtl.TextMatrix(iLoop, 23) = cboInst.List(0)
                    If adrsDtls("insFlag") = "R" Then msfEntryDtl.TextMatrix(iLoop, 23) = cboInst.List(1)
                    If adrsDtls("insFlag") = "U" Then msfEntryDtl.TextMatrix(iLoop, 23) = cboInst.List(2)
                    If adrsDtls("insFlag") = "C" Then msfEntryDtl.TextMatrix(iLoop, 23) = cboInst.List(3)
                 End If
                 If adrsDtls("T_AreaCode") <> "" Then msfEntryDtl.TextMatrix(iLoop, 24) = adrsDtls("T_AreaCode")
                 If adrsDtls("T_DeptCode") <> "" Then msfEntryDtl.TextMatrix(iLoop, 25) = adrsDtls("T_DeptCode")
                 
                 If adrsDtls("t_machinemodel") <> "" Then msfEntryDtl.TextMatrix(iLoop, 27) = adrsDtls("t_machinemodel")
                 If adrsDtls("T_Remarks") <> "" Then msfEntryDtl.TextMatrix(iLoop, 28) = adrsDtls("T_Remarks")
                 If adrsDtls("t_servicepack") <> "" Then msfEntryDtl.TextMatrix(iLoop, 29) = Trim(adrsDtls("t_servicepack"))
                 If adrsDtls("t_conver") <> "" Then msfEntryDtl.TextMatrix(iLoop, 30) = Trim(adrsDtls("t_conver"))

                If adrsDtls("divi") <> "" Then msfEntryDtl.TextMatrix(iLoop, 31) = Trim(adrsDtls("divi"))
                 If adrsDtls("t_conper") <> "" Then msfEntryDtl.TextMatrix(iLoop, 32) = Trim(adrsDtls("t_conper"))
                 If adrsDtls("t_phno") <> "" Then msfEntryDtl.TextMatrix(iLoop, 33) = Trim(adrsDtls("t_phno"))
                 'T_InsFlag
                  If adrsDtls("f_backline") <> "" Then
                  If adrsDtls("f_backline") = "Y" Then msfEntryDtl.TextMatrix(iLoop, 34) = "Yes"
                  If adrsDtls("f_backline") = "N" Then msfEntryDtl.TextMatrix(iLoop, 34) = "No"
                  End If
                  If adrsDtls("t_oemvendor") <> "" Then msfEntryDtl.TextMatrix(iLoop, 35) = Trim(adrsDtls("t_oemvendor"))
                 If adrsDtls("t_servicepack") <> "" Then msfEntryDtl.TextMatrix(iLoop, 36) = Trim(adrsDtls("t_servicepack"))
                 If adrsDtls("d_SPEDt") <> "" Then msfEntryDtl.TextMatrix(iLoop, 37) = Format(adrsDtls("d_SPEDt"), "dd/MMM/yyyy")
                 If adrsDtls("d_edd") <> "" Then msfEntryDtl.TextMatrix(iLoop, 38) = Format(adrsDtls("d_edd"), "dd/MMM/yyyy")

                                 ' f_backline , t_oemvendor, t_servicepack, d_SPEDt
                 .row = iLoop
                 .Col = 1
'                 Set msfEntryDtl.CellPicture = LoadPicture(App.Path & "\PIC\Help.bmp")
                 Set msfEntryDtl.CellPicture = mdifrmCSMS.imlClaspAction.ListImages("HelpDtl").Picture
                 adrsDtls.MoveNext
            End With
        Next iLoop
    End If
    End If
End Sub
Private Function doDbInsert() As Boolean
Dim iLoop As Integer
Dim strsql As String
Dim strSlaType As String
Dim strOlsrFlag As String
Dim strDesFlag As String
Dim strPendFlag As String
Dim strStatus As String

    If cboSlaType.ListIndex = 0 Then strSlaType = "N"
    If cboSlaType.ListIndex = 1 Then strSlaType = "S"
        
    If txtOrgLoc = txtSupLoc Then strOlsrFlag = "1"
    If txtOrgLoc <> txtSupLoc Then strOlsrFlag = "2"
    
    On Error GoTo ERR_HANDLER
    adcnDb.BeginTrans
    
    Call doReplaceQuotes(Me)
    
    strStatus = "C"
    
    If strMode = "INSERT" Then
       Call doDocgen("INS", True)
       txtInstno = "W" & Mid(Year(Date), 3, 2) & udtdocInfo.docNo
       txtInstno.Tag = udtdocInfo.docRecordNo
    ElseIf strMode = "MODIFY" Then
    
       strsql = " Delete From Tbl_installation_OldConfiguration Where n_recordid =" & Val(txtInstno.Tag) & ""
       Call doSqlDelete(strsql)

       strsql = " Delete From Tbl_installation Where n_recordid =" & Val(txtInstno.Tag) & ""
       Call doSqlDelete(strsql)
       
       strsql = " Delete From tbl_Installation_Sun Where n_recordid =" & Val(txtInstno.Tag) & ""
       Call doSqlDelete(strsql)
              
    End If
    txtSlaRemarks = removeEnter(txtSlaRemarks)
    
    For iLoop = 1 To msfEntryDtl.Rows - 1
        If msfEntryDtl.TextMatrix(iLoop, 20) <> "" Then
           If strStatus <> "P" Then strStatus = "C"
        ElseIf msfEntryDtl.TextMatrix(iLoop, 20) = "" Then
           strStatus = "P"
        End If
    Next iLoop
    strsql = " Insert InTo Tbl_installation (userid,N_recordid,T_ICNo,D_InstallDate,T_CustCode, " & _
            " T_AreaCode,T_DeptCode,T_Custname,T_AreaName,T_DeptName,T_OriginatingAName, " & _
            " T_SupportingANAme,T_orgAreaCode,T_supAreaCode,T_OENO,D_OEDate,T_BrOENo, " & _
            " D_BrOEDate,T_SLAType,T_PMFrequency,T_Remarks,T_SLARemarks,T_response,T_resolution," & _
            " T_sourceid,T_year,D_updateddate,T_ICSNo,T_Status  "
    If Trim(txtCommitDate) <> "" Then strsql = strsql & ", commiteddate "
    strsql = strsql & ",t_pono ) Values  ( '" & udtUserInfo.userId & "'," & Val(txtInstno.Tag) & ", " & _
            " '" & Trim(txtInstno) & "'," & _
            " " & glblDateConnect & Format(dtpDate, glblDateFormat) & glblDateConnect & " ," & _
            " '" & lblCustName.Tag & "','" & lblArea.Tag & "','" & lblDept.Tag & "', " & _
            " '" & Trim(txtCustomerName) & "','" & Trim(txtarea) & "','" & Trim(txtdept) & "'," & _
            " '" & Trim(txtOrgLoc) & "','" & Trim(txtSupLoc) & "','" & Trim(lblOrgLoc.Tag) & "', " & _
            " '" & Trim(lblSuppLoc.Tag) & "','" & Trim(txtoeno) & "'," & _
            " " & glblDateConnect & Format(dtpOeDate, glblDateFormat) & glblDateConnect & " ," & _
            " '" & Trim(txtbranchOeNo) & "', " & _
            " " & glblDateConnect & Format(dtpBranchOeDate, glblDateFormat) & glblDateConnect & " ," & _
            " '" & strSlaType & "','" & Trim(cboPmFrequency) & "'," & _
            " '" & Trim(txtSpecialCommitment) & "','" & Trim(txtSlaRemarks) & "'," & _
            " '" & cboResponse & "','" & cboResolution & "'," & _
            " '" & udtsourceInfo.strSourceID & "','" & Year(glblServerDate) & "', " & _
            " " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & "," & Val(txtOrderValue) & ",'" & strStatus & "'"
    If Trim(txtCommitDate) <> "" Then strsql = strsql & " ," & glblDateConnect & Format(txtCommitDate, glblDateFormat) & glblDateConnect & " "
    strsql = strsql & ",'" & Trim(txt_POno) & "') "
    
    If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER

    For iLoop = 1 To msfEntryDtl.Rows - 1
    
     strsql = "select  * from tbl_CustDept where T_DeptName = '" & txtSupLoc & "' "
             Call doSqlSelect(strsql, adrsamcdept)
        If msfEntryDtl.TextMatrix(iLoop, 18) <> "" Then
           strDesFlag = "Y"
        ElseIf msfEntryDtl.TextMatrix(iLoop, 18) = "" Then
           strDesFlag = "N"
        End If
        If msfEntryDtl.TextMatrix(iLoop, 20) <> "" Then
           strPendFlag = "C"
           If strStatus <> "P" Then strStatus = "C"
        ElseIf msfEntryDtl.TextMatrix(iLoop, 20) = "" Then
           strPendFlag = "P"
           strStatus = "P"
        End If
        
        strsql = " Insert InTo Tbl_installation_OldConfiguration (userid,chdflg,t_conper,t_phno,divi,N_ICConfigNo,n_recordid," & _
                 " T_machinemodel,T_MachineNumber,T_OriginatingAName,T_SupportingANAme," & _
                 " T_Address,T_AreaCode,T_DeptCode," & _
                 " N_WarrantyPeriod,T_InsFlag,T_ConfigDetails,T_OlsrFlag,T_conflag," & _
                 " N_Saleprice,N_AMCValue,T_DollarFlag,T_OlsrRefNo,T_WarrantyType," & _
                 " T_LocalPurchase,T_Despatched ,T_DespatchedAName,T_InvNo," & _
                 " T_sourceid,T_year,T_Flag,T_HostId,T_Remarks  "

        If msfEntryDtl.TextMatrix(iLoop, 20) <> "" Then strsql = strsql & " ,D_WarrantyStDate"
        If msfEntryDtl.TextMatrix(iLoop, 22) <> "" Then strsql = strsql & " ,D_WarrantyEndDate"
        If msfEntryDtl.TextMatrix(iLoop, 18) <> "" Then strsql = strsql & " ,T_DespatchedDt"
        '''''''''''''''''''''change by pandian ''''''''''''''
       
'Dim rsdep As New ADODB.Recordset
dep = ""
'rsdep.Open "select T_DeptCode from tbl_CustDept where T_DeptName='" + msfEntryDtl.TextMatrix(iLoop, 3) + "'", adcnDb, adOpenKeyset
If adrsamcdept.EOF = False And adrsamcdept.BOF = False Then
dep = adrsamcdept!T_DeptCode
End If
adrsamcdept.Close
Set adrsamcdept = Nothing


Dim rsarea As New ADODB.Recordset
area = ""
rsarea.Open "select T_AreaCode from tbl_CustArea where T_AreaName='" + msfEntryDtl.TextMatrix(iLoop, 2) + "'", adcnDb, adOpenKeyset
If rsarea.EOF = False And rsarea.BOF = False Then
area = rsarea(0)
End If
rsarea.Close
Set rsarea = Nothing

        msfEntryDtl.TextMatrix(iLoop, 24) = area
        msfEntryDtl.TextMatrix(iLoop, 25) = dep
        '''''''''''''''''''''change by pandian ''''''''''''''
        strsql = strsql & " ,t_servicepack,t_conver,f_backline,t_oemvendor,d_SPEDt,d_edd,T_InvDt) VALUES ('" & udtUserInfo.userId & "','" & msfEntryDtl.TextMatrix(iLoop, 39) & "','" & msfEntryDtl.TextMatrix(iLoop, 32) & "','" & msfEntryDtl.TextMatrix(iLoop, 33) & "','" & msfEntryDtl.TextMatrix(iLoop, 31) & "'," & msfEntryDtl.TextMatrix(iLoop, 0) & "," & Val(txtInstno.Tag) & "," & _
                 " '" & msfEntryDtl.TextMatrix(iLoop, 27) & "'," & _
                 " '" & msfEntryDtl.TextMatrix(iLoop, 10) & "'," & _
                 " '" & Trim(txtOrgLoc) & "','" & Trim(txtSupLoc) & "', " & _
                 " '" & msfEntryDtl.TextMatrix(iLoop, 4) & "'," & _
                 " '" & msfEntryDtl.TextMatrix(iLoop, 24) & "'," & _
                 " '" & msfEntryDtl.TextMatrix(iLoop, 25) & "'," & _
                 "  " & Val(msfEntryDtl.TextMatrix(iLoop, 21)) & "," & _
                 " '" & strPendFlag & "' ," & _
                 " '" & msfEntryDtl.TextMatrix(iLoop, 9) & "'," & _
                 " '" & strOlsrFlag & "','N', " & _
                 "  " & Val(msfEntryDtl.TextMatrix(iLoop, 11)) & "," & _
                 "  " & Int(Val(msfEntryDtl.TextMatrix(iLoop, 11)) * 0.12) & "," & _
                 " '" & Mid(UCase(msfEntryDtl.TextMatrix(iLoop, 13)), 1, 1) & "'," & _
                 " '" & msfEntryDtl.TextMatrix(iLoop, 15) & "'," & _
                 " '" & Mid(UCase(msfEntryDtl.TextMatrix(iLoop, 14)), 1, 2) & "'," & _
                 " '" & Mid(msfEntryDtl.TextMatrix(iLoop, 17), 1, 1) & "'," & _
                 " '" & strDesFlag & "'," & _
                 " '" & msfEntryDtl.TextMatrix(iLoop, 19) & "'," & _
                 " '" & msfEntryDtl.TextMatrix(iLoop, 16) & "'," & _
                 " '" & udtsourceInfo.strSourceID & "','" & Year(glblServerDate) & "'," & _
                 " '" & Mid(UCase(msfEntryDtl.TextMatrix(iLoop, 23)), 1, 1) & "'," & _
                 " '" & msfEntryDtl.TextMatrix(iLoop, 26) & "', " & _
                 " '" & msfEntryDtl.TextMatrix(iLoop, 28) & "' "
        If msfEntryDtl.TextMatrix(iLoop, 20) <> "" Then strsql = strsql & " ," & glblDateConnect & Format(msfEntryDtl.TextMatrix(iLoop, 20), glblDateFormat) & glblDateConnect & " "
        If msfEntryDtl.TextMatrix(iLoop, 22) <> "" Then strsql = strsql & " ," & glblDateConnect & Format(msfEntryDtl.TextMatrix(iLoop, 22), glblDateFormat) & glblDateConnect & " "
        If msfEntryDtl.TextMatrix(iLoop, 18) <> "" Then strsql = strsql & " ," & glblDateConnect & Format(msfEntryDtl.TextMatrix(iLoop, 18), glblDateFormat) & glblDateConnect & " "
        strsql = strsql & ",' ' + '" & msfEntryDtl.TextMatrix(iLoop, 29) & "','" & msfEntryDtl.TextMatrix(iLoop, 30) & "','" & Mid(msfEntryDtl.TextMatrix(iLoop, 34), 1, 1) & "','" & msfEntryDtl.TextMatrix(iLoop, 35) & "'," & glblDateConnect & Format(msfEntryDtl.TextMatrix(iLoop, 37), glblDateFormat) & glblDateConnect & " ," & glblDateConnect & Format(msfEntryDtl.TextMatrix(iLoop, 38), glblDateFormat) & glblDateConnect & "," & glblDateConnect & Format(msfEntryDtl.TextMatrix(iLoop, 40), glblDateFormat) & glblDateConnect & " )"
        
        
        If doSqlInsert(strsql) = False Then
       GoTo ERR_HANDLER
        End If
        
    Next iLoop
    
    If chk_assign.Value = 1 Then
    adcnDb.Execute "update tbl_installation set chdfull='Yes' ,userid = '" & udtUserInfo.userId & "' where t_icno='" & Trim(txtInstno) & "'"
    
    Else
    adcnDb.Execute "update tbl_installation set chdfull='',chdflg='Yes' ,userid = '" & udtUserInfo.userId & "' where t_icno='" & Trim(txtInstno) & "'"
    End If
        
    If msfSundtls.Rows > 1 Then
       For iLoop = 1 To msfSundtls.Rows - 1
           strsql = " Insert InTo tbl_Installation_Sun (userid,N_srno,N_ICConfigNo,n_recordid,T_ServiceType," & _
                    " D_WarrantyStDate,D_WarrantyEndDate,N_WarrantyPeriod,T_sourceid,T_year,t_sunreg)" & _
                    " VALUES  ('" & udtUserInfo.userId & "'," & iLoop & "," & msfSundtls.TextMatrix(iLoop, 1) & ", " & _
                    " " & Val(txtInstno.Tag) & ",'" & msfSundtls.TextMatrix(iLoop, 6) & "'," & _
                    " " & glblDateConnect & Format(msfSundtls.TextMatrix(iLoop, 7), glblDateFormat) & glblDateConnect & " ," & _
                    " " & glblDateConnect & Format(msfSundtls.TextMatrix(iLoop, 9), glblDateFormat) & glblDateConnect & " ," & _
                    " " & msfSundtls.TextMatrix(iLoop, 8) & ",'" & udtsourceInfo.strSourceID & "','" & Year(glblServerDate) & "','" & msfSundtls.TextMatrix(iLoop, 10) & "') "
           If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER
       Next iLoop
    End If
    
    adcnDb.CommitTrans
    doDbInsert = True
    Exit Function
    
ERR_HANDLER:
    adcnDb.RollbackTrans
    Call doMsgDisplay("ASSL2016")
    doDbInsert = False
End Function
Private Function doDbup() As Boolean
Dim iLoop As Integer
Dim strsql As String
Dim strSlaType As String
Dim strOlsrFlag As String
Dim strDesFlag As String
Dim strPendFlag As String
Dim strStatus As String

    If cboSlaType.ListIndex = 0 Then strSlaType = "N"
    If cboSlaType.ListIndex = 1 Then strSlaType = "S"
        
    If txtOrgLoc = txtSupLoc Then strOlsrFlag = "1"
    If txtOrgLoc <> txtSupLoc Then strOlsrFlag = "2"
    
    On Error GoTo ERR_HANDLER
    adcnDb.BeginTrans
    
    Call doReplaceQuotes(Me)
    
    strStatus = "C"
    
    If strMode = "INSERT" Then
      ' Call doDocgen("INS", True)
       'txtInstno = "W" & Mid(Year(Date), 3, 2) & udtdocInfo.docNo
       'txtInstno.Tag = udtdocInfo.docRecordNo
    ElseIf strMode = "MODIFY" Then
    
       'strsql = " Delete From Tbl_installation_OldConfiguration Where n_recordid =" & Val(txtInstno.Tag) & " and N_ICConfigNo"
       'Call doSqlDelete(strsql)

       'strsql = " Delete From Tbl_installation Where n_recordid =" & Val(txtInstno.Tag) & ""
       'Call doSqlDelete(strsql)
       
       'strsql = " Delete From tbl_Installation_Sun Where n_recordid =" & Val(txtInstno.Tag) & " and N_ICConfigNo"
       'Call doSqlDelete(strsql)
              
    End If
    txtSlaRemarks = removeEnter(txtSlaRemarks)
    
    For iLoop = 1 To msfEntryDtl.Rows - 1
    If strMode = "MODIFY" Then
   
       strsql = " Delete From Tbl_installation_OldConfiguration Where n_recordid =" & Val(txtInstno.Tag) & " and N_ICConfigNo=" & Val(msfEntryDtl.TextMatrix(iLoop, 0)) & ""
       Call doSqlDelete(strsql)

       'strsql = " Delete From Tbl_installation Where n_recordid =" & Val(txtInstno.Tag) & ""
       'Call doSqlDelete(strsql)
       
       strsql = " Delete From tbl_Installation_Sun Where n_recordid =" & Val(txtInstno.Tag) & " and N_ICConfigNo=" & Val(msfEntryDtl.TextMatrix(iLoop, 0)) & ""
       Call doSqlDelete(strsql)
              
    End If
        If msfEntryDtl.TextMatrix(iLoop, 20) <> "" Then
           If strStatus <> "P" Then strStatus = "C"
        ElseIf msfEntryDtl.TextMatrix(iLoop, 20) = "" Then
           strStatus = "P"
        End If
    Next iLoop
    'strsql = " Insert InTo Tbl_installation (N_recordid,T_ICNo,D_InstallDate,T_CustCode, " & _
            " T_AreaCode,T_DeptCode,T_Custname,T_AreaName,T_DeptName,T_OriginatingAName, " & _
            " T_SupportingANAme,T_orgAreaCode,T_supAreaCode,T_OENO,D_OEDate,T_BrOENo, " & _
            " D_BrOEDate,T_SLAType,T_PMFrequency,T_Remarks,T_SLARemarks,T_response,T_resolution," & _
            " T_sourceid,T_year,D_updateddate,T_ICSNo,T_Status  "
    'If Trim(txtCommitDate) <> "" Then strsql = strsql & ", commiteddate "
    'strsql = strsql & ",t_pono ) Values  ( " & Val(txtInstno.Tag) & ", " & _
            " '" & Trim(txtInstno) & "'," & _
            " " & glblDateConnect & Format(dtpDate, glblDateFormat) & glblDateConnect & " ," & _
            " '" & lblCustName.Tag & "','" & lblArea.Tag & "','" & lblDept.Tag & "', " & _
            " '" & Trim(txtCustomerName) & "','" & Trim(txtArea) & "','" & Trim(txtDept) & "'," & _
            " '" & Trim(txtOrgLoc) & "','" & Trim(txtSupLoc) & "','" & Trim(lblOrgLoc.Tag) & "', " & _
            " '" & Trim(lblSuppLoc.Tag) & "','" & Trim(txtOeNo) & "'," & _
            " " & glblDateConnect & Format(dtpOeDate, glblDateFormat) & glblDateConnect & " ," & _
            " '" & Trim(txtbranchOeNo) & "', " & _
            " " & glblDateConnect & Format(dtpBranchOeDate, glblDateFormat) & glblDateConnect & " ," & _
            " '" & strSlaType & "','" & Trim(cboPmFrequency) & "'," & _
            " '" & Trim(txtSpecialCommitment) & "','" & Trim(txtSlaRemarks) & "'," & _
            " '" & cboResponse & "','" & cboResolution & "'," & _
            " '" & udtsourceInfo.strSourceID & "','" & Year(glblServerDate) & "', " & _
            " " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & "," & Val(txtOrderValue) & ",'" & strStatus & "'"
    'If Trim(txtCommitDate) <> "" Then strsql = strsql & " ," & glblDateConnect & Format(txtCommitDate, glblDateFormat) & glblDateConnect & " "
    'strsql = strsql & ",'" & Trim(txt_POno) & "') "
    
    'If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER

    For iLoop = 1 To msfEntryDtl.Rows - 1
        strsql = "select  * from tbl_CustDept where T_DeptName = '" & txtSupLoc & "' "
             Call doSqlSelect(strsql, adrsamcdept)
        If msfEntryDtl.TextMatrix(iLoop, 18) <> "" Then
           strDesFlag = "Y"
        ElseIf msfEntryDtl.TextMatrix(iLoop, 18) = "" Then
           strDesFlag = "N"
        End If
        If msfEntryDtl.TextMatrix(iLoop, 20) <> "" Then
           strPendFlag = "C"
           If strStatus <> "P" Then strStatus = "C"
        ElseIf msfEntryDtl.TextMatrix(iLoop, 20) = "" Then
           strPendFlag = "P"
           strStatus = "P"
        End If
        
        strsql = " Insert InTo Tbl_installation_OldConfiguration (chdflg,t_conper,t_phno,divi,N_ICConfigNo,n_recordid," & _
                 " T_machinemodel,T_MachineNumber,T_OriginatingAName,T_SupportingANAme," & _
                 " T_Address,T_AreaCode,T_DeptCode," & _
                 " N_WarrantyPeriod,T_InsFlag,T_ConfigDetails,T_OlsrFlag,T_conflag," & _
                 " N_Saleprice,N_AMCValue,T_DollarFlag,T_OlsrRefNo,T_WarrantyType," & _
                 " T_LocalPurchase,T_Despatched ,T_DespatchedAName,T_InvNo," & _
                 " T_sourceid,T_year,T_Flag,T_HostId,T_Remarks  "

        If msfEntryDtl.TextMatrix(iLoop, 20) <> "" Then strsql = strsql & " ,D_WarrantyStDate"
        If msfEntryDtl.TextMatrix(iLoop, 22) <> "" Then strsql = strsql & " ,D_WarrantyEndDate"
        If msfEntryDtl.TextMatrix(iLoop, 18) <> "" Then strsql = strsql & " ,T_DespatchedDt"
        '''''''''''''''''''''change by pandian ''''''''''''''
       
Dim rsdep As New ADODB.Recordset
dep = ""
'rsdep.Open "select T_DeptCode from tbl_CustDept where T_DeptName='" + msfEntryDtl.TextMatrix(iLoop, 3) + "'", adcnDb, adOpenKeyset
If adrsamcdept.EOF = False And adrsamcdept.BOF = False Then
dep = adrsamcdept!T_DeptCode
End If
adrsamcdept.Close
Set adrsamcdept = Nothing


Dim rsarea As New ADODB.Recordset
area = ""
rsarea.Open "select T_AreaCode from tbl_CustArea where T_AreaName='" + msfEntryDtl.TextMatrix(iLoop, 2) + "'", adcnDb, adOpenKeyset
If rsarea.EOF = False And rsarea.BOF = False Then
area = rsarea(0)
End If
rsarea.Close
Set rsarea = Nothing

        msfEntryDtl.TextMatrix(iLoop, 24) = area
        msfEntryDtl.TextMatrix(iLoop, 25) = dep
        '''''''''''''''''''''change by pandian ''''''''''''''
        strsql = strsql & " ,t_servicepack,t_conver,f_backline,t_oemvendor,d_SPEDt,d_edd) VALUES ('" & msfEntryDtl.TextMatrix(iLoop, 39) & "','" & msfEntryDtl.TextMatrix(iLoop, 32) & "','" & msfEntryDtl.TextMatrix(iLoop, 33) & "','" & msfEntryDtl.TextMatrix(iLoop, 31) & "'," & msfEntryDtl.TextMatrix(iLoop, 0) & "," & Val(txtInstno.Tag) & "," & _
                 " '" & msfEntryDtl.TextMatrix(iLoop, 27) & "'," & _
                 " '" & msfEntryDtl.TextMatrix(iLoop, 10) & "'," & _
                 " '" & Trim(txtOrgLoc) & "','" & Trim(txtSupLoc) & "', " & _
                 " '" & msfEntryDtl.TextMatrix(iLoop, 4) & "'," & _
                 " '" & msfEntryDtl.TextMatrix(iLoop, 24) & "'," & _
                 " '" & msfEntryDtl.TextMatrix(iLoop, 25) & "'," & _
                 "  " & Val(msfEntryDtl.TextMatrix(iLoop, 21)) & "," & _
                 " '" & strPendFlag & "' ," & _
                 " '" & msfEntryDtl.TextMatrix(iLoop, 9) & "'," & _
                 " '" & strOlsrFlag & "','N', " & _
                 "  " & Val(msfEntryDtl.TextMatrix(iLoop, 11)) & "," & _
                 "  " & Val(msfEntryDtl.TextMatrix(iLoop, 12)) & "," & _
                 " '" & Mid(UCase(msfEntryDtl.TextMatrix(iLoop, 13)), 1, 1) & "'," & _
                 " '" & msfEntryDtl.TextMatrix(iLoop, 15) & "'," & _
                 " '" & Mid(UCase(msfEntryDtl.TextMatrix(iLoop, 14)), 1, 2) & "'," & _
                 " '" & Mid(msfEntryDtl.TextMatrix(iLoop, 17), 1, 1) & "'," & _
                 " '" & strDesFlag & "'," & _
                 " '" & msfEntryDtl.TextMatrix(iLoop, 19) & "'," & _
                 " '" & msfEntryDtl.TextMatrix(iLoop, 16) & "'," & _
                 " '" & udtsourceInfo.strSourceID & "','" & Year(glblServerDate) & "'," & _
                 " '" & Mid(UCase(msfEntryDtl.TextMatrix(iLoop, 23)), 1, 1) & "'," & _
                 " '" & msfEntryDtl.TextMatrix(iLoop, 26) & "', " & _
                 " '" & msfEntryDtl.TextMatrix(iLoop, 28) & "' "
        If msfEntryDtl.TextMatrix(iLoop, 20) <> "" Then strsql = strsql & " ," & glblDateConnect & Format(msfEntryDtl.TextMatrix(iLoop, 20), glblDateFormat) & glblDateConnect & " "
        If msfEntryDtl.TextMatrix(iLoop, 22) <> "" Then strsql = strsql & " ," & glblDateConnect & Format(msfEntryDtl.TextMatrix(iLoop, 22), glblDateFormat) & glblDateConnect & " "
        If msfEntryDtl.TextMatrix(iLoop, 18) <> "" Then strsql = strsql & " ," & glblDateConnect & Format(msfEntryDtl.TextMatrix(iLoop, 18), glblDateFormat) & glblDateConnect & " "
        strsql = strsql & ",' ' + '" & msfEntryDtl.TextMatrix(iLoop, 29) & "','" & msfEntryDtl.TextMatrix(iLoop, 30) & "','" & Mid(msfEntryDtl.TextMatrix(iLoop, 34), 1, 1) & "','" & msfEntryDtl.TextMatrix(iLoop, 35) & "'," & glblDateConnect & Format(msfEntryDtl.TextMatrix(iLoop, 37), glblDateFormat) & glblDateConnect & "," & glblDateConnect & Format(msfEntryDtl.TextMatrix(iLoop, 38), glblDateFormat) & glblDateConnect & "  )"
        
        
        If doSqlInsert(strsql) = False Then
       GoTo ERR_HANDLER
        End If
        
    Next iLoop
        
    If msfSundtls.Rows > 1 Then
       For iLoop = 1 To msfSundtls.Rows - 1
           strsql = " Insert InTo tbl_Installation_Sun (N_srno,N_ICConfigNo,n_recordid,T_ServiceType," & _
                    " D_WarrantyStDate,D_WarrantyEndDate,N_WarrantyPeriod,T_sourceid,T_year,t_sunreg)" & _
                    " VALUES  (" & iLoop & "," & msfSundtls.TextMatrix(iLoop, 1) & ", " & _
                    " " & Val(txtInstno.Tag) & ",'" & msfSundtls.TextMatrix(iLoop, 6) & "'," & _
                    " " & glblDateConnect & Format(msfSundtls.TextMatrix(iLoop, 7), glblDateFormat) & glblDateConnect & " ," & _
                    " " & glblDateConnect & Format(msfSundtls.TextMatrix(iLoop, 9), glblDateFormat) & glblDateConnect & " ," & _
                    " " & msfSundtls.TextMatrix(iLoop, 8) & ",'" & udtsourceInfo.strSourceID & "','" & Year(glblServerDate) & "','" & msfSundtls.TextMatrix(iLoop, 10) & "') "
           If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER
       Next iLoop
    End If
    
    adcnDb.CommitTrans
    doDbup = True
    Exit Function
    
ERR_HANDLER:
    adcnDb.RollbackTrans
    Call doMsgDisplay("ASSL2016")
   doDbup = False
End Function

Private Sub cmdsubmit_Click()

    If getformValidate(Me, txtAddress, cboProgCat, txtPrdType, txtPrdMake, txtPrdModel) = False Then Exit Sub
    
    If Trim(txtDespatchedDt) <> "" Then
       If Trim(txtDespatchedFrom) = "" Then
          Call doMsgDisplay("ASSL2025", "Despatched Location")
          If txtDespatchedFrom.Enabled = True Then txtDespatchedFrom.SetFocus
          Exit Sub
       End If
    End If
    
    If Trim(txtDespatchedFrom) <> "" Then
       If Trim(txtDespatchedDt) = "" Then
          Call doMsgDisplay("ASSL2025", "Despatched Date")
          If txtDespatchedDt.Enabled = True Then txtDespatchedDt.SetFocus
          Exit Sub
       End If
    End If
     If cbo_backln.ListIndex = 0 Then
'         If Len(txtMcNumber) = 0 Then
'         MsgBox ("Please Enter Machine Number")
'         txtMcNumber.SetFocus
'         Exit Sub
'         End If
         If Len(txt_oemvendor) = 0 Then
         MsgBox ("Please Enter OEM/Vendor Name")
         'txt_oemvendor.SetFocus
         Call doSelMake(True, txt_oemvendor)
          Exit Sub
         End If
         End If
'    If Trim(txtInstStDt) <> "" Then
'       If Trim(txtmths) = "" Or Val(txtmths) = 0 Then
'          Call doMsgDisplay("ASSL2025", "No Of Months")
'          If txtmths.Enabled = True Then txtmths.SetFocus
'          Exit Sub
'       End If
'    End If
    
    If getformValidate(Me, txtQty, cboInstallType) = False Then Exit Sub
    If Trim(txtMcNumber) <> "" Then
If Val(txtQty) = 1 Then
Dim chkmno As New ADODB.Recordset
If chkmno.State = 1 Then
chkmno.Close
End If
chkmno.Open "select count(*) from tbl_installation_oldconfiguration where t_machinenumber='" & Trim(txtMcNumber) & "'", adcnDb, adOpenKeyset
If chkmno(0) > 0 Then
MsgBox "Machine No Already Exist!", vbInformation, "CSMS"
txtMcNumber.SetFocus
Exit Sub
Else
'Call doDbup
End If
End If

End If
      If Val(txtQty) > 1 And Trim(txtMcNumber) <> "" Then
      MsgBox "Machine no should not be duplicate! Please enter machine no one by one.", vbInformation, "CSMS"
      txtMcNumber = ""
      End If
        
         
    Call doAddFlexGrid
   ' Call doDbup
    txtMcNumber = ""
    'Call doClearControl
End Sub

Private Function doClearControl()
    txtCustArea = ""
    cboProgCat.ListIndex = -1
    txtPrdModel = ""
    'txtAmcValue = ""
   ' txtOlsrRefNo = ""
    txtDespatchedDt = ""
    txtInstStDt = ""
    cboInstallType.ListIndex = -1
   ' txtCustDept = ""
    txtPrdType = ""
    txtConfig = ""
   ' cboDollarOrd.ListIndex = 1
    txtInvNo = ""
    txtDespatchedFrom = ""
    txtmths = ""
    txtAddress = ""
    txtPrdMake = ""
    txtSalePrice = ""
   ' cboCarryIn.ListIndex = -1
    'cboLocPurchase.ListIndex = 1
    txtMcNumber = ""
    txtInstEndDt = ""
    txtQty = ""
    lblModel1.Tag = ""
    txtServicePack = ""
    Option3.Value = False
    Option4.Value = False
End Function

Private Function doAddFlexGrid()
Dim iLoop As Integer
Dim introw As Integer
Dim intMax As Integer

introw = msfEntryDtl.Rows
intMax = introw + Val(txtQty) - 1
For iLoop = introw To intMax
    With msfEntryDtl
         .Rows = msfEntryDtl.Rows + 1
         If iLoop > 1 Then
            .TextMatrix(iLoop, 0) = Val(.TextMatrix(iLoop - 1, 0) + 1)
         Else
            .TextMatrix(iLoop, 0) = iLoop
         End If
         .TextMatrix(iLoop, 1) = "" ' Config no( Conversion No)
         .TextMatrix(iLoop, 2) = txtCustArea
       '  .TextMatrix(iLoop, 3) = txtCustDept
         .TextMatrix(iLoop, 4) = txtAddress
         .TextMatrix(iLoop, 5) = cboProgCat
         .TextMatrix(iLoop, 6) = txtPrdType
         .TextMatrix(iLoop, 7) = txtPrdMake
         .TextMatrix(iLoop, 8) = txtPrdModel
         .TextMatrix(iLoop, 9) = txtConfig
                  .TextMatrix(iLoop, 10) = txtMcNumber
                .TextMatrix(iLoop, 11) = txtSalePrice
         '.TextMatrix(iLoop, 12) = txtAmcValue
         '.TextMatrix(iLoop, 13) = cboDollarOrd
         '.TextMatrix(iLoop, 14) = cboCarryIn
         '.TextMatrix(iLoop, 15) = txtOlsrRefNo
         .TextMatrix(iLoop, 16) = txtInvNo
         '.TextMatrix(iLoop, 17) = cboLocPurchase
         .TextMatrix(iLoop, 18) = Format(txtDespatchedDt, "dd/MMM/yyyy")
         .TextMatrix(iLoop, 19) = txtDespatchedFrom
         
         .TextMatrix(iLoop, 20) = Format(txtInstStDt, "dd/MMM/yyyy")
         .TextMatrix(iLoop, 21) = txtmths
         .TextMatrix(iLoop, 22) = Format(txtInstEndDt, "dd/MMM/yyyy")
         .TextMatrix(iLoop, 23) = cboInstallType
         If Trim(txtCustArea) <> "" Then .TextMatrix(iLoop, 24) = lblCustArea.Tag
        ' If Trim(txtCustDept) <> "" Then .TextMatrix(iLoop, 25) = lblCustDept.Tag
         '.TextMatrix(iLoop, 26) = txtHostId
         .TextMatrix(iLoop, 27) = lblModel1.Tag
         .TextMatrix(iLoop, 28) = Trim(txtReason)
         .TextMatrix(iLoop, 29) = Trim(txtServicePack1)
         .TextMatrix(iLoop, 30) = "WAR"
         If Option3.Value = True Then
         .TextMatrix(iLoop, 31) = "GSD"
         ElseIf Option4.Value = True Then
         .TextMatrix(iLoop, 31) = "ESD"
         End If
         .TextMatrix(iLoop, 32) = Trim(tper.Text)
         .TextMatrix(iLoop, 33) = Trim(tphn.Text)
         .TextMatrix(iLoop, 34) = cbo_backln
         .TextMatrix(iLoop, 35) = Trim(txt_oemvendor.Text)
         .TextMatrix(iLoop, 36) = Trim(txtServicePack1.Text)
         .TextMatrix(iLoop, 37) = Trim(txt_SPEDt.Text)
         .TextMatrix(iLoop, 38) = Trim(dtEDD.Text)
         .TextMatrix(iLoop, 39) = drp_chd2.Text
        .TextMatrix(iLoop, 40) = dtInvoice_ins.Text
         .row = iLoop
         .Col = 1
'         Set msfEntryDtl.CellPicture = LoadPicture(App.Path & "\PIC\Help.bmp")
         Set msfEntryDtl.CellPicture = mdifrmCSMS.imlClaspAction.ListImages("HelpDtl").Picture
         
    End With
Next iLoop

End Function

Private Sub cmdSunDespatch_Click()
    mnvSun.Value = Now
    mnvSun.Visible = True
    strDateFlag = "SunDespatch"
End Sub

Private Sub cmdSunDtlCancel_Click()
    Call doUnlockfrm(Me)
    Call doRemoveCntrl
    fraSunDtl.Visible = False
End Sub

Private Sub cmdSunDtlOk_Click()
Dim iLoop As Integer
Dim intMonth As Integer
   
    intMonth = 0
    '''''''''''''''''''''''''' change by pandian ''''''''''

' '''''''''''''''''''''''''' change by pandian ''''''''''
    If getformValidate(Me, txtInsArea, txtInsAdd, txtProdType, txtProdModel) = False Then Exit Sub
        
    If Trim(txtSunDespOn) <> "" Then
       If Trim(txtSunDespLoc) = "" Then
          Call doMsgDisplay("ASSL2025", "Despatched Location")
          If txtSunDespLoc.Enabled = True Then txtSunDespLoc.SetFocus
          Exit Sub
       End If
    End If
    
    If Trim(txtSunDespLoc) <> "" Then
       If Trim(txtSunDespOn) = "" Then
          Call doMsgDisplay("ASSL2025", "Despatched Date")
          If txtSunDespOn.Enabled = True Then txtSunDespOn.SetFocus
          Exit Sub
       End If
    End If
    If Trim(txtSunWarrStDate) <> "" Then
       If Trim(txtsunmonths) = "" Or Val(txtsunmonths) = 0 Then
          Call doMsgDisplay("ASSL2025", "No Of Months")
          If txtsunmonths.Enabled = True Then txtsunmonths.SetFocus
          Exit Sub
       End If
    End If
        
'    If Val(txtSunMonths) > 0 Then
'       If Trim(txtSunWarrStDate) = "" Then
'          Call doMsgDisplay("ASSL2025", "Warranty Start Date")
'          If txtSunWarrStDate.Enabled = True Then txtSunWarrStDate.SetFocus
'          Exit Sub
'       End If
'    End If
    
    If Trim(txtSunWarrStDate) <> "" Then
       For iLoop = 0 To txtNoOfMonths.count - 1
           If Val(txtNoOfMonths(iLoop)) = 0 Then
              Call doMsgDisplay("ASSL2025", "No Of Months")
              If txtNoOfMonths(iLoop).Enabled = True Then txtNoOfMonths(iLoop).SetFocus
              Exit Sub
           ElseIf Trim(txtServType(iLoop)) = "" Then
              Call doMsgDisplay("ASSL2025", "Service Type")
              If txtServType(iLoop).Enabled = True Then txtServType(iLoop).SetFocus
              Exit Sub
           Else
              intMonth = intMonth + Val(txtNoOfMonths(iLoop))
           End If
       Next iLoop
       'For Sun Seperate WarEnd date starts here
'       If intMonth < Val(txtSunMonths) Then
'          Call doMsgDisplay("ASSL9999", "Total Warranty Period Should Be Equal To " & Val(txtSunMonths))
'          If txtNoOfMonths(txtSunSrNo.count - 1).Enabled = True Then txtNoOfMonths(txtSunSrNo.count - 1).SetFocus
'          Exit Sub
'       End If
       'For Sun Seperate WarEnd date ends here

    End If
     If Trim(txtSunMcNo) <> "" Then
     If sun_machine <> txtSunMcNo Then
     
    Dim chkmno As New ADODB.Recordset
If chkmno.State = 1 Then
chkmno.Close
End If
chkmno.Open "select count(*) from tbl_installation_oldconfiguration where t_machinenumber='" & Trim(txtSunMcNo) & "'", adcnDb, adOpenKeyset
If chkmno(0) > 0 Then
MsgBox "Machine No Already Exist!", vbInformation, "CSMS"
txtSunMcNo.SetFocus
Exit Sub
End If
End If
End If
If cbo_backln2.ListIndex = 0 Then
'         If Len(txtSunMcNo) = 0 Then
'         MsgBox ("Please Enter Machine Number")
'         txtSunMcNo.SetFocus
'         Exit Sub
'         End If
         If Len(txt_oemvendor2) = 0 Then
         MsgBox ("Please Select OEM/Vendor Name")
         Call doSelMake(True, txt_oemvendor2)
         Exit Sub
         End If
  End If

    Call doDelSunFlex(txtProductCat.Tag)
    Call doAssignSunFlex
    Call doAssignSunFlexDtls
    Call doUnlockfrm(Me)
    Call doRemoveCntrl
    fraSunDtl.Visible = False
     If strMode = "MODIFY" Then
       If doDbup = True Then
       sun_machine = ""
          'Call doMsgDisplay("ASSL2015", "Updated")
          'Call doLoadData("ServerDate")
       End If
       End If
End Sub

Private Function doAssignSunFlexDtls()
Dim iLoop As Integer
    With msfEntryDtl
         iLoop = .row
         
         .TextMatrix(iLoop, 2) = txtInsArea
        ' .TextMatrix(iLoop, 3) = txtInsDept
         .TextMatrix(iLoop, 4) = txtInsAdd
         .TextMatrix(iLoop, 6) = txtProdType
         .TextMatrix(iLoop, 8) = txtProdModel
         .TextMatrix(iLoop, 9) = txtSunConfig
         .TextMatrix(iLoop, 10) = txtSunMcNo
         .TextMatrix(iLoop, 11) = txtSunSalePrice
         '.TextMatrix(iLoop, 12) = txtSunAMCValue
         '.TextMatrix(iLoop, 13) = cboSunDollar
         '.TextMatrix(iLoop, 15) = txtSunOlsrRefNo
         .TextMatrix(iLoop, 16) = txtSunInvNo
         
         .TextMatrix(iLoop, 18) = Format(txtSunDespOn, "dd/MMM/yyyy")
         .TextMatrix(iLoop, 19) = txtSunDespLoc
         .TextMatrix(iLoop, 20) = Format(txtSunWarrStDate, "dd/MMM/yyyy")
         .TextMatrix(iLoop, 21) = txtsunmonths
         .TextMatrix(iLoop, 22) = Format(txtSunWarrantyEndDate, "dd/MMM/yyyy")
         '.TextMatrix(iLoop, 26) = txtSunHostId
         
         .TextMatrix(iLoop, 24) = lblInsArea.Tag
       ' If Trim(txtCustDept) <> "" Then .TextMatrix(iLoop, 25) = lblInsDept.Tag
         .TextMatrix(iLoop, 23) = txtSunInsType
         .TextMatrix(iLoop, 27) = lblProdModel.Tag
         .TextMatrix(iLoop, 28) = Trim(txtSunReason)
         .TextMatrix(iLoop, 29) = Trim(txtSunServicePack)
         If Option5.Value = True Then
         .TextMatrix(iLoop, 31) = "GSD"
         ElseIf Option6.Value = True Then
         .TextMatrix(iLoop, 31) = "ESD"
         End If
         .TextMatrix(iLoop, 32) = Trim(txtper)
         .TextMatrix(iLoop, 33) = Trim(txtphone)
         .TextMatrix(iLoop, 34) = cbo_backln2
         .TextMatrix(iLoop, 35) = txt_oemvendor2
         .TextMatrix(iLoop, 36) = txtSunServicePack
         .TextMatrix(iLoop, 37) = Format(txt_SPEDt2, "dd/MMM/yyyy")
         .TextMatrix(iLoop, 38) = Format(dtEDD2, "dd/MMM/yyyy")
         
         .TextMatrix(iLoop, 39) = drp_chd3.Text
            .TextMatrix(iLoop, 40) = InvSunDt.Text
    End With
    
End Function

Private Function doDelSunFlex(strConfigSrno)
Dim iLoop As Integer
Dim jLoop As Integer
Dim intCount As Integer
If msfSundtls.Rows > 1 Then
   intCount = msfSundtls.Rows - 2
   With msfSundtls
   
100:    For iLoop = 1 To msfSundtls.Rows - 2
            If .TextMatrix(iLoop, 1) = strConfigSrno Then
               For jLoop = iLoop To msfSundtls.Rows - 2
                   .TextMatrix(jLoop, 1) = .TextMatrix(jLoop + 1, 1)
                   .TextMatrix(jLoop, 3) = .TextMatrix(jLoop + 1, 3)
                   .TextMatrix(jLoop, 4) = .TextMatrix(jLoop + 1, 4)
                   .TextMatrix(jLoop, 5) = .TextMatrix(jLoop + 1, 5)
                   .TextMatrix(jLoop, 6) = .TextMatrix(jLoop + 1, 6)
                   .TextMatrix(jLoop, 7) = .TextMatrix(jLoop + 1, 7)
                   .TextMatrix(jLoop, 8) = .TextMatrix(jLoop + 1, 8)
                   .TextMatrix(jLoop, 9) = .TextMatrix(jLoop + 1, 9)
                   .TextMatrix(jLoop, 10) = .TextMatrix(jLoop + 1, 10)
                Next jLoop
                msfSundtls.Rows = msfSundtls.Rows - 1
                GoTo 100
            End If
        Next iLoop
        If .TextMatrix(.Rows - 1, 1) = strConfigSrno Then msfSundtls.Rows = msfSundtls.Rows - 1
            
            
     End With
End If
End Function

Private Sub doAssignSunFlex()

Dim introw As Integer
Dim intMax As Integer
Dim iLoop As Integer

introw = msfSundtls.Rows
intMax = introw + txtSunSrNo.count


With msfSundtls
     For iLoop = introw To intMax - 1
         If Trim(txtSunWarrStDate) <> "" Then
            .Rows = .Rows + 1
            .TextMatrix(iLoop, 1) = txtProductCat.Tag  ' Sr No Corr First Dtls
            .TextMatrix(iLoop, 2) = iLoop
            .TextMatrix(iLoop, 3) = txtProdModel       ' Model
            .TextMatrix(iLoop, 4) = txtSunMcNo         ' M/C No
            '.TextMatrix(iLoop, 5) = txtSunHostId       ' Host Id
            .TextMatrix(iLoop, 6) = txtServType(iLoop - introw) ' Service Type
            .TextMatrix(iLoop, 7) = Format(txtWarrStDtlDate(iLoop - introw), "dd/MMM/yyyy") ' Warr St Date
            .TextMatrix(iLoop, 8) = txtNoOfMonths(iLoop - introw) ' No Of Months
            .TextMatrix(iLoop, 9) = Format(txtWarrEndDate(iLoop - introw), "dd/MMM/yyyy") ' Warr End Date
            .TextMatrix(iLoop, 10) = cboSunReg ' Warr End Date

         End If
     Next iLoop
End With

End Sub


Private Sub cmdSunWarr_Click()
    mnvSun.Value = Now
    strDateFlag = "SunInstDate"
   
    mnvSun.Visible = True
End Sub

Private Sub cmdWarr_Click()
    mnvDtls.Value = Now
    mnvDtls.Visible = True
 
    strDateDtlFlag = "WarrStDtl"
End Sub

'Private Sub dtpSunWarrStDate_Change()
'    txtSunWarrStDate = Format(dtpSunWarrStDate.Value, glblDateFormat)
'End Sub

Private Sub dtpBranchOeDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub dtpOeDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub Form_Load()
    Call doFormSettings(Me)
    Call doLoadList
    Call doInitializeCntrl
    Call doGridEntrySet
    Call doGridSunDtl
    Call doLoadData("ServerDate")
    fraInstallation.Visible = False
    dtpDate.Enabled = False
    cbo_backln.ListIndex = 1
    
    drp_chd1.ListIndex = -1
    drp_chd2.ListIndex = -1
    drp_chd3.ListIndex = -1
    
End Sub

Private Function doInitializeCntrl()
    cmdInstStDate.Width = 255
    cmdInstStDate.Height = 285
    cmdInstStDate.Caption = "...."
    cmdWarr.Width = 255
    cmdWarr.Height = 285
    cmdWarr.Caption = "...."
    cmdDespatched.Width = 255
    cmdDespatched.Height = 285
    cmdDespatched.Caption = "...."
    cmdDespatcheddDt.Width = 255
    cmdDespatcheddDt.Height = 285
    cmdDespatcheddDt.Caption = "...."
     cmdInv.Width = 255
    cmdInstStDate.Height = 285
    cmdInstStDate.Caption = "...."
    
    cmdSunDespatch.Width = 255
    cmdSunDespatch.Height = 285
    cmdSunDespatch.Caption = "...."
    cmdSunWarr.Width = 255
    cmdSunWarr.Height = 285
    cmdSunWarr.Caption = "...."
    cmdSPEDt.Width = 255
    cmdSPEDt.Height = 285
    cmdSPEDt.Caption = "...."
    cmdSPEDt1.Width = 255
    cmdSPEDt1.Height = 285
    cmdSPEDt1.Caption = "...."
    cmdSPEDt2.Width = 255
    cmdSPEDt2.Height = 285
    cmdSPEDt2.Caption = "...."
    cmddtEDD1.Width = 255
    cmddtEDD1.Height = 285
    cmddtEDD1.Caption = "...."
    cmdEDD2.Width = 255
     cmdEDD2.Height = 285
     cmdEDD2.Caption = "...."
    cmddtEDD.Width = 255
    cmddtEDD.Height = 285
    cmddtEDD.Caption = "...."
End Function

Private Function doLoadList()
Dim adrsSerType As New ADODB.Recordset
Dim adrsFrequency As New ADODB.Recordset
Dim iLoop As Integer
Dim jLoop As Integer
Dim strsql As String
    jLoop = 0
'    strsql = "Select T_Servicetype,N_recordid From tbl_ServiceType Order By N_recordid "
'    Call doSqlSelect(strsql, adrsSerType)
    
    strsql = "Select T_PMFrequency,N_recordid From tbl_PMFrequency Order By N_recordid "
    Call doSqlSelect(strsql, adrsFrequency)


'    Call doDataListAdd(adrsSerType, cboCustType, "T_Servicetype")
    Call doDataListAdd(adrsFrequency, cboPmFrequency, "T_PMFrequency")
    Call doUserListadd(cboSlaType, "Std Agreement", "24X7 Agreement")
    Call doUserListadd(cboProgCat, "Machine", "Peripheral", "Software", "Network")
    Call doUserListadd(cboProdDtlCat, "Machine", "Peripheral", "Software", "Network")
    Call doUserListadd(txtProductCat, "Machine", "Peripheral", "Software", "Network")
    Call doUserListadd(cboInstallType, "Installation", "Rental", "Upgradation", "Capex")
    Call doUserListadd(cboInst, "Installation", "Rental", "Upgradation", "Capex")
    Call doUserListadd(txtSunInsType, "Installation", "Rental", "Upgradation", "Capex")
    'Call doUserListadd(cboCarryIn, "On Site", "Carry-In")
    'Call doUserListadd(cboChangeCarryIn, "On Site", "Carry-In")
   'Call doUserListadd(cboLocPurchase, "Yes", "No")
    'Call doUserListadd(cboLocalPurchase, "Yes", "No")
    'Call doUserListadd(cboDollarOrd, "Yes", "No")
    'Call doUserListadd(cboChangeDollarOrder, "Yes", "No")
    'Call doUserListadd(cboSunDollar, "Yes", "No")
    Call doUserListadd(cboSunReg, "Yes", "No")
    For iLoop = 2 To 24 Step 2
        cboResponse.AddItem iLoop
        cboResponse.ListIndex = jLoop
        cboResponse.ItemData(jLoop) = jLoop + 1
        jLoop = jLoop + 1
    Next iLoop
    cboResponse.ListIndex = -1
    jLoop = 0
    
    For iLoop = 2 To 72 Step 2
        cboResolution.AddItem iLoop
        cboResolution.ListIndex = jLoop
        cboResolution.ItemData(jLoop) = jLoop + 1
        jLoop = jLoop + 1
    Next iLoop
    cboResolution.ListIndex = -1
    
'    cboCustType.ListIndex = 0
    cboSlaType.ListIndex = 0
    'cboProgCat.ListIndex = 0
End Function

Private Function doSelCustomer()
Dim adrsCommon As New ADODB.Recordset
Dim lstItmAdd As ListItem
Dim strsql As String

    strsql = " Select a.T_CustName,a.T_CustCode,a.T_AreaCode,a.T_DeptCode,b.T_AreaName," & _
             " c.T_DeptName  FROM tbl_Customer as a,tbl_CustArea as b,tbl_CustDept as c " & _
             " Where  a.T_AreaCode = b.T_AreaCode  AND  a.T_DeptCode = c.T_DeptCode   "
    If Trim(txtSearch) <> "" Then strsql = strsql & " AND  T_CustName like '" & Trim(txtSearch) & "%' "
    strsql = strsql & " Order By T_CustName "
      
    Call doSqlSelect(strsql, adrsCommon)
        
    If adrsCommon.RecordCount > 0 Then
        adrsCommon.MoveFirst
        With lstCommon
             .ListItems.Clear
             If adrsCommon.RecordCount > 0 Then
                adrsCommon.MoveFirst
                While Not adrsCommon.EOF
                      Set lstItmAdd = .ListItems.Add(, , adrsCommon("T_CustName"))
                      If Not IsNull(adrsCommon("T_DeptName")) Then lstItmAdd.SubItems(1) = adrsCommon("T_DeptName")
                      If Not IsNull(adrsCommon("T_AreaName")) Then lstItmAdd.SubItems(2) = adrsCommon("T_AreaName")
                      
                      If Not IsNull(adrsCommon("T_CustCode")) Then lstItmAdd.SubItems(3) = adrsCommon("T_CustCode")
                      If Not IsNull(adrsCommon("T_DeptCode")) Then lstItmAdd.SubItems(4) = adrsCommon("T_DeptCode")
                      If Not IsNull(adrsCommon("T_AreaCode")) Then lstItmAdd.SubItems(5) = adrsCommon("T_AreaCode")
                      
                      adrsCommon.MoveNext
                Wend
             Else
                    Set adrsCommon = Nothing
             End If
             Set lstItmAdd = Nothing
        End With
        
        Set lstItmAdd = Nothing
       
    Else
       Call doMsgDisplay("ASSL2007")
    End If
    Set adrsCommon = Nothing
    
End Function

Private Sub imgHelpCustArea_Click()
    Call doSelArea(True, txtCustArea)
End Sub

Private Function doSelArea(blnFlag As Boolean, txtName As Control)
Dim strsql As String
    strsql = " Select T_AreaName,T_AreaCode FROM tbl_CustArea where T_sourceid = '" & lblSuppLoc.Tag & "' and T_AreaCode not in (select acode from tbl_areadupli) Order By T_AreaName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Area List", Replace(Trim(txtName), "'", "''"), blnFlag)
    txtName.Text = strSelName
    If txtName.Name = "txtCustArea" Then lblCustArea.Tag = strSelCode
'       txtAddress = strSelName
'    End If
    If txtName.Name = "txtInsArea" Then lblInsArea.Tag = strSelCode
    
    If txtName.Name = "txtCstArea" Then lblCstArea.Tag = strSelCode
    
End Function

Private Sub imgHelpCustDept_Click()
    'Call doSelDept(True, txtCustDept)
End Sub

Private Function doSelDept(blnFlag As Boolean, txtName As Control)
Dim strsql As String
    strsql = " Select T_DeptName,T_DeptCode FROM tbl_CustDept Order By T_DeptName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Department List", Replace(Trim(txtName), "'", "''"), blnFlag)
    txtName = strSelName
    'If txtName.Name = "txtCustDept" Then lblCustDept.Tag = strSelCode
    'If txtName.Name = "txtCstDept" Then lblCstDept.Tag = strSelCode
   ' If txtName.Name = "txtInsDept" Then lblInsDept.Tag = strSelCode
    
End Function

Private Sub imgHelpCustomer_Click()
    Call doSelCustomer
End Sub

Private Sub imgHelpDespatchedFrom_Click()
    Call doSelDesLoc(True, txtDespatchedFrom)
End Sub

Private Sub imgHelpDespatchedLoc_Click()
    Call doSelDesLoc(True, txtDespatchedLoc)
End Sub

Private Sub imgHelpInsArea_Click()
    Call doSelArea(True, txtInsArea)
End Sub

Private Sub imgHelpInsDept_Click()
   ' Call doSelDept(True, txtInsDept)
End Sub

Private Sub imgHelpInstArea_Click()
    Call doSelArea(True, txtCstArea)
End Sub

Private Sub imgHelpInstDept_Click()
   ' Call doSelDept(True, txtCstDept)
End Sub

Private Sub imgHelpOrgLoc_Click()
    Call doSellocation(True, txtOrgLoc)
End Sub

Private Function doSellocation(blnFlag As Boolean, txtName As Control)
Dim strsql As String
    strsql = " Select T_AName,T_sourceid FROM tbl_Area Order By T_AName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Location List", Replace(Trim(txtName), "'", "''"), blnFlag)
    txtName.Text = strSelName
    If txtName.Name = "txtOrgLoc" Then lblOrgLoc.Tag = strSelCode
    If txtName.Name = "txtSupLoc" Then
    lblSuppLoc.Tag = strSelCode
    Call OEcheck
    End If
    If txtName.Name = "txtSunDespLoc" Then lblSunDespLoc.Tag = strSelCode
    
End Function

Private Function doSelDesLoc(blnFlag As Boolean, txtName As Control)
Dim strsql As String
    strsql = " Select T_AName as area,T_AName FROM Tbl_DispArea Order By T_AName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Dispatch Location", Replace(Trim(txtName), "'", "''"), blnFlag)
    txtName.Text = strSelName
    
End Function


Private Sub imgHelpPrdMake_Click()
    Call doSelMake(True, txtPrdMake)
End Sub

Private Function doSelMake(blnFlag As Boolean, txtName As Control)
Dim strsql As String

    strsql = " Select T_VendorName,N_Recordid FROM Tbl_Vendor Order By T_VendorName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Make List", Replace(Trim(txtName), "'", "''"), blnFlag)
    txtName = strSelName
'   txtName.Tag = strSelCode
    
    
End Function

Private Sub imgHelpPrdModel_Click()
    Call doSelModel(True)
End Sub

Private Function doSelModel(blnFlag As Boolean)
Dim strsql As String

    If Trim(txtPrdType) = "" Then
       Call doMsgDisplay("ASSL2010", "Product Type")
       Exit Function
    ElseIf Trim(txtPrdMake) = "" Then
       Call doMsgDisplay("ASSL2010", "Product Make")
       Exit Function
    End If
    
    strsql = " Select t_machinemodelname,N_recordid FROM Tbl_machine_model Where N_recordid not in (00811,00404,05418,00846,00400,00625,00402,00403,00406,00407,00408,00367,00707,00129,00712,00412,02237,03579,06028,00656,00413,00809,03152,03578,00646,04980,02257,02256,02259,03752,02253,02251,02252,00390,01086,00905,00789,00090,00395,00570,00671,01465,00096,04972,00109,04882,01493,00330,00814,00091,00111,00855,00854,03425,01494,04350,04991,02469,00115,04473,00953,02255,00692,00401,00652,00653,00943,00658,04688,00938,00944,00123,03151,01063,03505,00906,00612,02244,00546,01135,00640,00974,00572,00341,00392,00923,00393,00342,04046,00097,00396,00397,00098,00398,04501,02151,00920,00921,00651,00899,00962,00851,00734,00922,02241,00935,00384,00611,00887) and " & _
             " t_mtype ='" & Trim(txtPrdType) & "' And t_vendorname ='" & Trim(txtPrdMake) & "' " & _
             " Order By t_machinemodelname "
      
      
      
    Call frmLstVew4model.dolvwcommonadd(strsql, "Department List", Replace(Trim(txtPrdModel), "'", "''"), blnFlag, txtPrdMake, txtPrdType)
    txtPrdModel = strSelName
    lblModel1.Tag = strSelCode
    
End Function


Private Sub imgHelpPrdType_Click()
    Call doSelType(True)
    txtPrdModel = ""
End Sub

Private Function doSelType(blnFlag As Boolean)
Dim strsql As String

    If cboProgCat = "" Then
       Call doMsgDisplay("ASSL2010", "Product Category")
       Exit Function
    End If

    strsql = " Select T_MType,N_recordid FROM Tbl_Machine_Type "
      
    If cboProgCat.ListIndex = 0 Then strsql = strsql & "  Where T_Flag ='M'"
    
    If cboProgCat.ListIndex = 1 Then strsql = strsql & "  Where T_Flag ='P'"
    
    If cboProgCat.ListIndex = 2 Then strsql = strsql & "  Where T_Flag ='S'"
    
    If cboProgCat.ListIndex = 3 Then strsql = strsql & "  Where T_Flag ='N'"
      
    strsql = strsql & "  Order By T_MType "
      
    Call frmLstVew.dolvwcommonadd(strsql, "M/C Type List", Replace(Trim(txtPrdType), "'", "''"), blnFlag)
    txtPrdType = strSelName
'   txtPrdType.Tag = strSelCode
    
'   txtPrdModel = ""
    
End Function

Private Sub imgHelpProductMake_Click()
    Call doSelMake(True, txtPrdMak)
    txtPrdMdl = ""
End Sub

Private Sub imgHelpProductModel_Click()
    Call doSelDtlModel(True)
End Sub

Private Function doSelDtlModel(blnFlag As Boolean)
Dim strsql As String

    If Trim(txtPrdTyp) = "" Then
       Call doMsgDisplay("ASSL2010", "Product Type")
       Exit Function
    ElseIf Trim(txtPrdMak) = "" Then
       Call doMsgDisplay("ASSL2010", "Product Make")
       Exit Function
    End If
    
    strsql = " Select t_machinemodelname,N_recordid FROM Tbl_machine_model Where N_recordid not in (00811,00404,05418,00846,00400,00625,00402,00403,00406,00407,00408,00367,00707,00129,00712,00412,02237,03579,06028,00656,00413,00809,03152,03578,00646,04980,02257,02256,02259,03752,02253,02251,02252,00390,01086,00905,00789,00090,00395,00570,00671,01465,00096,04972,00109,04882,01493,00330,00814,00091,00111,00855,00854,03425,01494,04350,04991,02469,00115,04473,00953,02255,00692,00401,00652,00653,00943,00658,04688,00938,00944,00123,03151,01063,03505,00906,00612,02244,00546,01135,00640,00974,00572,00341,00392,00923,00393,00342,04046,00097,00396,00397,00098,00398,04501,02151,00920,00921,00651,00899,00962,00851,00734,00922,02241,00935,00384,00611,00887) and " & _
             " t_mtype ='" & Trim(txtPrdTyp) & "' And t_vendorname ='" & Trim(txtPrdMak) & "' " & _
             " Order By t_machinemodelname "
      
      
    Call frmLstVew4model.dolvwcommonadd(strsql, "Department List", Replace(Trim(txtPrdMdl), "'", "''"), blnFlag, txtPrdMak, txtPrdTyp)
    txtPrdMdl = strSelName
    lblModel2.Tag = strSelCode
    
End Function
Private Sub imgHelpProductType_Click()
    Call doSelDtlType(True)
    txtPrdMdl = ""
End Sub

Private Function doSelDtlType(blnFlag As Boolean)
Dim strsql As String

    If cboProdDtlCat = "" Then
       Call doMsgDisplay("ASSL2010", "Product Category")
       Exit Function
    End If

    strsql = " Select T_MType,N_recordid FROM Tbl_Machine_Type "
      
    If cboProdDtlCat.ListIndex = 0 Then strsql = strsql & "  Where T_Flag ='M'"
    
    If cboProdDtlCat.ListIndex = 1 Then strsql = strsql & "  Where T_Flag ='P'"
    
    If cboProdDtlCat.ListIndex = 2 Then strsql = strsql & "  Where T_Flag ='S'"
    
    If cboProdDtlCat.ListIndex = 3 Then strsql = strsql & "  Where T_Flag ='N'"
      
    strsql = strsql & "  Order By T_MType "
      
    Call frmLstVew.dolvwcommonadd(strsql, "M/C Type List", Replace(Trim(txtPrdTyp), "'", "''"), blnFlag)
    txtPrdTyp = strSelName
    txtPrdTyp.Tag = strSelCode
    
    txtPrdModel = ""
    
End Function


Private Sub imgHelpSevType_Click(Index As Integer)
    Call doSelSerType(True, Index)
End Sub

Private Function doSelSerType(blnFlag As Boolean, Index As Integer)
Dim strsql As String

    strsql = "Select T_Servicetype,N_recordid From tbl_ServiceType Order By N_recordid "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Service Type", Replace(Trim(txtServType(Index)), "'", "''"), blnFlag)
    txtServType(Index) = strSelName
    
End Function

Private Sub imgHelpSunDespLoc_Click()
    Call doSelDesLoc(True, txtSunDespLoc)
End Sub

Private Sub imgHelpSunModel_Click()
    Call doSelSunModel(True)
End Sub

Private Function doSelSunModel(blnFlag As Boolean)
Dim strsql As String

    If Trim(txtProdType) = "" Then
       Call doMsgDisplay("ASSL2010", "Product Type")
       Exit Function
    End If
    
    strsql = " Select t_machinemodelname,N_recordid FROM Tbl_machine_model Where N_recordid not in (00811,00404,05418,00846,00400,00625,00402,00403,00406,00407,00408,00367,00707,00129,00712,00412,02237,03579,06028,00656,00413,00809,03152,03578,00646,04980,02257,02256,02259,03752,02253,02251,02252,00390,01086,00905,00789,00090,00395,00570,00671,01465,00096,04972,00109,04882,01493,00330,00814,00091,00111,00855,00854,03425,01494,04350,04991,02469,00115,04473,00953,02255,00692,00401,00652,00653,00943,00658,04688,00938,00944,00123,03151,01063,03505,00906,00612,02244,00546,01135,00640,00974,00572,00341,00392,00923,00393,00342,04046,00097,00396,00397,00098,00398,04501,02151,00920,00921,00651,00899,00962,00851,00734,00922,02241,00935,00384,00611,00887) and " & _
             " t_mtype ='" & Trim(txtProdType) & "' And t_vendorname ='" & Trim(txtProdMake) & "' " & _
             " Order By t_machinemodelname "
            
    Call frmLstVew4model.dolvwcommonadd(strsql, "Model List", Replace(Trim(txtProdModel), "'", "''"), blnFlag, txtProdMake, txtProdType)
    txtProdModel = strSelName
    lblProdModel.Tag = strSelCode
    
End Function

Private Sub imgHelpSunType_Click()
    Call doSelSunType(True)
End Sub

Private Function doSelSunType(blnFlag As Boolean)
Dim strsql As String

    strsql = " Select T_MType,N_recordid FROM Tbl_Machine_Type "
      
    If txtProductCat = "Machine" Then strsql = strsql & "  Where T_Flag ='M'"
    
    If txtProductCat = "Peripheral" Then strsql = strsql & "  Where T_Flag ='P'"
    
    If txtProductCat = "Software" Then strsql = strsql & "  Where T_Flag ='S'"
    
    If txtProductCat = "Network" Then strsql = strsql & "  Where T_Flag ='N'"
      
    strsql = strsql & "  Order By T_MType "
      
    Call frmLstVew.dolvwcommonadd(strsql, "M/C Type List", Replace(Trim(txtProdType), "'", "''"), blnFlag)
    txtProdType = strSelName
    lblProdType.Tag = strSelCode
    
    txtProdModel = ""
    lblProdModel.Tag = ""
End Function

Private Sub imgHelpSupLOc_Click()
    Call doSellocation(True, txtSupLoc)
End Sub

Private Sub lblAdd_Click(Index As Integer)
Dim iLoop As Integer
Dim intMonthCount As Integer

    If Val(txtNoOfMonths(txtSunSrNo.count - 1)) = 0 Then
       Call doMsgDisplay("ASSL9999", "Enter No Of Months")
       If txtNoOfMonths(txtSunSrNo.count - 1).Enabled = True Then txtNoOfMonths(txtSunSrNo.count - 1).SetFocus
       Exit Sub
    End If
    
    For iLoop = 0 To txtSunSrNo.count - 1
        intMonthCount = intMonthCount + Val(txtNoOfMonths(iLoop))
    Next iLoop
    
    If intMonthCount >= Val(txtsunmonths) Then
       Call doMsgDisplay("ASSL9999", "Total Warranty Period Should Not Be Greater Than  " & Val(txtsunmonths))
       If txtNoOfMonths(txtSunSrNo.count - 1).Enabled = True Then txtNoOfMonths(txtSunSrNo.count - 1).SetFocus
       Exit Sub
    End If
    
    Call doAddCtrls
    txtWarrStDtlDate(txtSunSrNo.count - 1) = Format(DateAdd("d", 1, txtWarrEndDate(txtSunSrNo.count - 2)), "dd/MMM/yyyy")
End Sub

Private Sub lblDelete_Click(Index As Integer)
    Call doDelCntrl(Index)
End Sub

Private Function doDelCntrl(Index As Integer)
Dim dtEndMonth As Date
Dim iLoop As Integer
    
     txtSunSrNo(Index) = ""
     txtServType(Index) = ""
'    txtWarrStDtlDate(index) = ""
     txtNoOfMonths(Index) = ""
     txtWarrEndDate(Index) = ""
     txtSunSrNo(0) = 1
     
     If txtSunSrNo.count > 1 Then
        For iLoop = Index To txtSunSrNo.count - 2
            txtSunSrNo(iLoop) = iLoop + 1
            txtServType(iLoop) = txtServType(iLoop + 1)
'           txtWarrStDtlDate(iLoop) = txtWarrStDtlDate(iLoop + 1)
            txtNoOfMonths(iLoop) = txtNoOfMonths(iLoop + 1)
'           txtWarrEndDate(iLoop) = txtWarrEndDate(iLoop + 1)
            dtEndMonth = DateAdd("m", Val(txtNoOfMonths(iLoop)), txtWarrStDtlDate(iLoop))
            dtEndMonth = DateAdd("d", -1, dtEndMonth)
            txtWarrEndDate(iLoop) = Format(dtEndMonth, "dd/MMM/yyyy")
            
        Next iLoop
        pctInner.Height = pctInner.Height - txtSunSrNo(0).Height
        If pctInner.Height < pctOuter.Height Then
           VScrollBilling.Height = VScrollBilling.Height - txtSunSrNo(0).Height
        End If
    
        On Error Resume Next
         
        iLoop = txtSunSrNo.count - 1
        Unload txtSunSrNo(iLoop)
        Unload txtServType(iLoop)
        Unload txtWarrStDtlDate(iLoop)
        Unload txtNoOfMonths(iLoop)
        Unload txtWarrEndDate(iLoop)
        Unload imgHelpSevType(iLoop)
        Unload lblAdd(iLoop)
        Unload lblDelete(iLoop)
    
     Else
        VScrollBilling.Height = txtSunSrNo(0).Height
     End If
     pctInner.Top = 0


End Function


Private Sub lstCommon_Click()
    If lstCommon.SelectedItem Is Nothing Then Exit Sub
    txtCustomerName = lstCommon.SelectedItem
    txtdept = lstCommon.SelectedItem.SubItems(1)
    txtarea = lstCommon.SelectedItem.SubItems(2)
    
    lblCustName.Tag = lstCommon.SelectedItem.SubItems(3)
    lblDept.Tag = lstCommon.SelectedItem.SubItems(4)
    lblArea.Tag = lstCommon.SelectedItem.SubItems(5)
    
End Sub

Private Sub lstCommon_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
    lstCommon.SortKey = ColumnHeader.Index - 1
    'Set Sorted to True to sort the list.
    lstCommon.Sorted = True
End Sub

Private Sub lstCommon_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
       Call lstCommon_Click
       If txtCustomerName.Enabled = True Then txtCustomerName.SetFocus
    End If
End Sub

Private Sub lvwInstallation_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
    lvwInstallation.SortKey = ColumnHeader.Index - 1
    'Set Sorted to True to sort the list.
    lvwInstallation.Sorted = True
End Sub

Private Sub lvwInstallation_DblClick()
    Call cmdAction_Click(3)
End Sub

Private Sub mnvDate_DateClick(ByVal DateClicked As Date)
    If strDateFlag = "InstDate" Then
        txtInstStDt = Format(mnvDate.Value, "dd/MMM/yyyy")
        Call txtInstStDt_LostFocus
    ElseIf strDateFlag = "Despatch" Then
        txtDespatchedDt = Format(mnvDate.Value, "dd/MMM/yyyy")
      ElseIf strDateFlag = "SPEDate" Then
        txt_SPEDt = Format(mnvDate.Value, "dd/MMM/yyyy")
    ElseIf strDateFlag = "EDD" Then
       dtEDD = Format(mnvDate.Value, "dd/MMM/yyyy")
        ElseIf strDateFlag = "InvDt2" Then
     dtInvoice_ins = Format(mnvDate.Value, "dd/MMM/yyyy")
    End If
    
    mnvDate.Visible = False
End Sub


Private Sub mnvDtls_DateClick(ByVal DateClicked As Date)
    If strDateDtlFlag = "DespatchDtl" Then
        txtDespatchedOn = Format(mnvDtls.Value, "dd/MMM/yyyy")
    ElseIf strDateDtlFlag = "WarrStDtl" Then
        txtWarrStDate = Format(mnvDtls.Value, "dd/MMM/yyyy")
        Call txtWarrStDate_LostFocus
      ElseIf strDateDtlFlag = "SPEDtl" Then
      txt_SPEDt1 = Format(mnvDtls.Value, "dd/MMM/yyyy")
       ElseIf strDateDtlFlag = "EDDDtl" Then
      dtEDD1 = Format(mnvDtls.Value, "dd/MMM/yyyy")
     ElseIf strDateDtlFlag = "InvDtl" Then
     dtInvoice = Format(mnvDtls.Value, "dd/MMM/yyyy")
    End If
    
    mnvDtls.Visible = False
        
End Sub

Private Sub mnvSun_DateClick(ByVal DateClicked As Date)
    If strDateFlag = "SunInstDate" Then
        txtSunWarrStDate = Format(mnvSun.Value, "dd/MMM/yyyy")
        Call txtSunWarrStDate_KeyPress(0)
        Call txtSunWarrStDate_LostFocus
    ElseIf strDateFlag = "SunDespatch" Then
        txtSunDespOn = Format(mnvSun.Value, "dd/MMM/yyyy")
    ElseIf strDateFlag = "SunSPEDt" Then
      txt_SPEDt2 = Format(mnvSun.Value, "dd/MMM/yyyy")
      ElseIf strDateFlag = "SunEDD" Then
      dtEDD2 = Format(mnvSun.Value, "dd/MMM/yyyy")
    ElseIf strDateFlag = "Invsun" Then
      InvSunDt = Format(mnvSun.Value, "dd/MMM/yyyy")
    End If
    
    mnvSun.Visible = False
End Sub

Private Sub msfEntryDtl_DblClick()
mod_machine = ""
sun_machine = ""
Dim strsql As String
    If msfEntryDtl.Col = 1 And msfEntryDtl.row > 0 Then
       Call doLockfrm(Me)
       If UCase(msfEntryDtl.TextMatrix(msfEntryDtl.row, 7)) = "SUN" Then
            
'
'      .Col = 20
'      .ColWidth(20) = 1500
'      .Text = "Warr St Date"
            Call doAssignSunDtls
            fraSunDtl.Visible = True
            fraSunDtl.Enabled = True
       Else
            Call doAssignDtls
            fraModify.Visible = True
            fraModify.Enabled = True
       End If
    End If
    If msfEntryDtl.Col = 4 And msfEntryDtl.row > 0 Then
        If MsgBox("Do U Want To Delete The Record", vbQuestion + vbYesNo, "CSMS") = vbYes Then

      strsql = " Delete From Tbl_installation_OldConfiguration Where n_recordid =" & Val(txtInstno.Tag) & " and N_ICConfigNo=" & Val(msfEntryDtl.TextMatrix(msfEntryDtl.row, 0)) & ""
       Call doSqlDelete(strsql)

       'strsql = " Delete From Tbl_installation Where n_recordid =" & Val(txtInstno.Tag) & ""
       'Call doSqlDelete(strsql)
       
       strsql = " Delete From tbl_Installation_Sun Where n_recordid =" & Val(txtInstno.Tag) & " and N_ICConfigNo=" & Val(msfEntryDtl.TextMatrix(msfEntryDtl.row, 0)) & ""
       Call doSqlDelete(strsql)
       Else
       Exit Sub
       End If
       Call doDelSunFlex(msfEntryDtl.TextMatrix(msfEntryDtl.row, 0))
       Call doDeleteFlexCol(msfEntryDtl.row)
    End If
    If msfEntryDtl.Col = 2 And msfEntryDtl.row > 0 Then
    Call doDelSunFlex(msfEntryDtl.TextMatrix(msfEntryDtl.row, 0))
       Call doDeleteFlexCol(msfEntryDtl.row)
    End If
End Sub

Private Function doAssignSunDtls()
Dim iLoop As Integer

    With msfEntryDtl
         iLoop = .row
         txtProductCat.Tag = .TextMatrix(iLoop, 0)
         txtInsArea = .TextMatrix(iLoop, 2)
         'txtInsDept = .TextMatrix(iLoop, 3)
         txtInsAdd = .TextMatrix(iLoop, 4)
         txtProductCat = .TextMatrix(iLoop, 5)
         txtProdType = .TextMatrix(iLoop, 6)
         txtProdMake = .TextMatrix(iLoop, 7)
         txtProdModel = .TextMatrix(iLoop, 8)
         txtSunConfig = .TextMatrix(iLoop, 9)
         txtSunMcNo = .TextMatrix(iLoop, 10)
         sun_machine = txtSunMcNo
         txtSunSalePrice = .TextMatrix(iLoop, 11)
        ' txtSunAMCValue = .TextMatrix(iLoop, 12)
         'txtSunDollar = .TextMatrix(iLoop, 13)
       '  cboSunDollar = .TextMatrix(iLoop, 13)
       '  txtSunCarryIn = .TextMatrix(iLoop, 14)
        ' txtSunOlsrRefNo = .TextMatrix(iLoop, 15)
         txtSunInvNo = .TextMatrix(iLoop, 16)
         txtSunLocal = .TextMatrix(iLoop, 17)
         txtSunDespOn = Format(.TextMatrix(iLoop, 18), "dd/MMM/yyyy")
         txtSunDespLoc = .TextMatrix(iLoop, 19)
         txtSunWarrStDate = Format(.TextMatrix(iLoop, 20), "dd/MMM/yyyy")
         txtsunmonths = .TextMatrix(iLoop, 21)
         txtSunWarrantyEndDate = Format(.TextMatrix(iLoop, 22), "dd/MMM/yyyy")
         txtSunInsType = .TextMatrix(iLoop, 23)
        ' txtSunHostId = .TextMatrix(iLoop, 26)
         txtWarrStDtlDate(0) = .TextMatrix(iLoop, 20)
         lblProdModel.Tag = .TextMatrix(iLoop, 27)
         txtSunReason = .TextMatrix(iLoop, 28)
         txtSunServicePack = .TextMatrix(iLoop, 29)
         If .TextMatrix(iLoop, 31) = "GSD" Then
         Option5.Value = True
         Option6.Value = False
         ElseIf .TextMatrix(iLoop, 31) = "ESD" Then
         Option5.Value = False
         Option6.Value = True
         End If
         txtper = .TextMatrix(iLoop, 32)
         txtphone = .TextMatrix(iLoop, 33)
         dtEDD2 = .TextMatrix(iLoop, 38)
           If .TextMatrix(iLoop, 34) = "Yes" Then
         Label18(5).Visible = True
        txt_oemvendor2.Visible = True
         txtSunServicePack.Visible = True
         cmdSPEDt2.Visible = True
        txt_SPEDt2.Visible = True
        imgHelpOemMake2.Visible = True
     ' Label18(4).Visible = True
     ' txt_oemvendor1.Visible = True
      'txt_oemrefno1.Visible = True
      ' txt_oemhelpline1.Visible = True
       cbo_backln2.ListIndex = 0
     'cbo_backln2 = .TextMatrix(iLoop, 34)
     txt_oemvendor2 = .TextMatrix(iLoop, 35)
      txt_SPEDt2 = .TextMatrix(iLoop, 37)
   
     'txt_oemrefno1 = .TextMatrix(iLoop, 33)
     'txt_oemhelpline1 = .TextMatrix(iLoop, 34)
     ElseIf .TextMatrix(iLoop, 34) = "No" Then
   '  cbo_backln2 = .TextMatrix(iLoop, 34)
    cbo_backln2.ListIndex = 1
      Label18(5).Visible = False
        txt_oemvendor2.Visible = False
         txtSunServicePack.Visible = False
         cmdSPEDt2.Visible = False
        txt_SPEDt2.Visible = False
      Label18(5).Visible = False
      imgHelpOemMake2.Visible = False
     End If
 InvSunDt = .TextMatrix(iLoop, 40)
         If Trim(.TextMatrix(iLoop, 39)) <> "" Then drp_chd3.Text = .TextMatrix(iLoop, 39) Else drp_chd3.ListIndex = -1
         
         txtSunQty = 1
    End With

    txtSunSrNo(0) = 1
    
    If msfSundtls.Rows > 1 Then
       With msfEntryDtl
            For iLoop = 1 To msfSundtls.Rows - 1
                If msfEntryDtl.TextMatrix(.row, 0) = msfSundtls.TextMatrix(iLoop, 1) Then
                   Call doAddCtrls
                   txtSunSrNo(txtSunSrNo.count - 2) = txtSunSrNo.count - 1
                   txtServType(txtSunSrNo.count - 2) = msfSundtls.TextMatrix(iLoop, 6)
                   txtWarrStDtlDate(txtSunSrNo.count - 2) = msfSundtls.TextMatrix(iLoop, 7)
                   txtNoOfMonths(txtSunSrNo.count - 2) = msfSundtls.TextMatrix(iLoop, 8)
                   txtWarrEndDate(txtSunSrNo.count - 2) = msfSundtls.TextMatrix(iLoop, 9)
                   cboSunReg = msfSundtls.TextMatrix(iLoop, 10)
                End If
            Next iLoop
            Call doDelCntrl(txtSunSrNo.count - 1)
       End With
    End If
    
End Function

Private Function doAssignDtls()
Dim iLoop As Integer

    With msfEntryDtl
   'MsgBox .Row
         iLoop = .row
         txtCstArea = .TextMatrix(iLoop, 2)
        ' txtCstDept = .TextMatrix(iLoop, 3)
         txtInstAddress = .TextMatrix(iLoop, 4)
         cboProdDtlCat = .TextMatrix(iLoop, 5)
         txtPrdTyp = .TextMatrix(iLoop, 6)
         txtPrdMak = .TextMatrix(iLoop, 7)
         txtPrdMdl = .TextMatrix(iLoop, 8)
         txtConfiguration = .TextMatrix(iLoop, 9)
         txtMachineNumber = .TextMatrix(iLoop, 10)
         mod_machine = txtMachineNumber
         txtChangeSalePrice = .TextMatrix(iLoop, 11)
        ' txtChangeAmcValue = .TextMatrix(iLoop, 12)
        ' cboChangeDollarOrder = .TextMatrix(iLoop, 13)
         'cboChangeCarryIn = .TextMatrix(iLoop, 14)
        ' txtChangeOlsrRefNo = .TextMatrix(iLoop, 15)
         txtInvoiceNo = .TextMatrix(iLoop, 16)
         'cboLocalPurchase = .TextMatrix(iLoop, 17)
         txtDespatchedOn = Format(.TextMatrix(iLoop, 18), "dd/MMM/yyyy")
         txtDespatchedLoc = .TextMatrix(iLoop, 19)
         txtWarrStDate = Format(.TextMatrix(iLoop, 20), "dd/MMM/yyyy")
         txtMonths = .TextMatrix(iLoop, 21)
         txtWarrantyEndDt = Format(.TextMatrix(iLoop, 22), "dd/MMM/yyyy")
         cboInst = .TextMatrix(iLoop, 23)
         lblCstArea.Tag = .TextMatrix(iLoop, 24)
        ' lblCstDept.Tag = .TextMatrix(iLoop, 25)
         lblModel2.Tag = .TextMatrix(iLoop, 27)
         txtDtlReason = .TextMatrix(iLoop, 28)
         txtServicePack = .TextMatrix(iLoop, 29)
         txtServicePack.Tag = .TextMatrix(iLoop, 30)
         If .TextMatrix(iLoop, 31) = "GSD" Then
         Option1.Value = True
         Option2.Value = False
         ElseIf .TextMatrix(iLoop, 31) = "ESD" Then
         Option1.Value = False
         Option2.Value = True
         End If
         txtconper = .TextMatrix(iLoop, 32)
         txtphno = .TextMatrix(iLoop, 33)
           dtEDD1 = .TextMatrix(iLoop, 38)
         If .TextMatrix(iLoop, 34) = "Yes" Then
         Label18(4).Visible = True
        txt_oemvendor1.Visible = True
         txtServicePack.Visible = True
         cmdSPEDt1.Visible = True
        txt_SPEDt1.Visible = True
        imgHelpOemMake1.Visible = True
     ' Label18(4).Visible = True
     ' txt_oemvendor1.Visible = True
      'txt_oemrefno1.Visible = True
      ' txt_oemhelpline1.Visible = True
     'cbo_backln1 = .TextMatrix(iLoop, 34)
     cbo_backln1.ListIndex = 0
     txt_oemvendor1 = .TextMatrix(iLoop, 35)
      txt_SPEDt1 = .TextMatrix(iLoop, 37)
    
     'txt_oemrefno1 = .TextMatrix(iLoop, 33)
     'txt_oemhelpline1 = .TextMatrix(iLoop, 34)
     ElseIf .TextMatrix(iLoop, 34) = "No" Then
          cbo_backln1.ListIndex = 1
     'cbo_backln1 = .TextMatrix(iLoop, 34)
      Label18(4).Visible = False
        txt_oemvendor1.Visible = False
         txtServicePack.Visible = False
         cmdSPEDt1.Visible = False
        txt_SPEDt1.Visible = False
      Label18(4).Visible = False
       imgHelpOemMake1.Visible = False
  dtInvoice = Format(.TextMatrix(iLoop, 40), "dd/MMM/yyyy")
     End If
     If Trim(.TextMatrix(iLoop, 39)) <> "" Then drp_chd1.Text = .TextMatrix(iLoop, 39) Else drp_chd1.ListIndex = -1
         txtQuantity = 1
    End With
End Function

Private Function doAddCtrls()
Dim intIndx As Integer
intIndx = txtSunSrNo.count

VScrollBilling.Container = pctOuter
If VScrollBilling.Height + txtSunSrNo(0).Height >= pctOuter.Height Then
   VScrollBilling.Height = pctOuter.Height
   VScrollBilling.Visible = True
Else
   VScrollBilling.Height = VScrollBilling.Height + txtSunSrNo(0).Height
   VScrollBilling.Visible = True
End If

Load txtSunSrNo(intIndx)
     txtSunSrNo(intIndx).Top = txtSunSrNo(intIndx - 1).Top + txtSunSrNo(intIndx - 1).Height
     txtSunSrNo(intIndx).Left = txtSunSrNo(intIndx - 1).Left
     txtSunSrNo(intIndx).Container = pctInner
     txtSunSrNo(intIndx).TabIndex = txtSunSrNo(intIndx - 1).TabIndex + 1
     txtSunSrNo(intIndx).Tag = ""
     txtSunSrNo(intIndx) = ""
     txtSunSrNo(intIndx).Visible = True

Load txtServType(intIndx)
     txtServType(intIndx).Top = txtServType(intIndx - 1).Top + txtServType(intIndx - 1).Height
     txtServType(intIndx).Left = txtServType(intIndx - 1).Left
     txtServType(intIndx).Container = pctInner
     txtServType(intIndx) = ""
     txtServType(intIndx).TabIndex = txtSunSrNo(intIndx).TabIndex + 1
     txtServType(intIndx).Visible = True

Load imgHelpSevType(intIndx)
     imgHelpSevType(intIndx).Top = imgHelpSevType(intIndx - 1).Top + imgHelpSevType(intIndx - 1).Height
     imgHelpSevType(intIndx).Left = imgHelpSevType(intIndx - 1).Left
     imgHelpSevType(intIndx).Container = pctInner
     imgHelpSevType(intIndx).Visible = True


Load txtWarrStDtlDate(intIndx)
     txtWarrStDtlDate(intIndx).Top = txtWarrStDtlDate(intIndx - 1).Top + txtWarrStDtlDate(intIndx - 1).Height
     txtWarrStDtlDate(intIndx).Left = txtWarrStDtlDate(intIndx - 1).Left
     txtWarrStDtlDate(intIndx).Container = pctInner
     txtWarrStDtlDate(intIndx) = ""
     txtWarrStDtlDate(intIndx).TabIndex = txtServType(intIndx).TabIndex + 1
     txtWarrStDtlDate(intIndx).Visible = True
     
Load txtNoOfMonths(intIndx)
     txtNoOfMonths(intIndx).Top = txtNoOfMonths(intIndx - 1).Top + txtNoOfMonths(intIndx - 1).Height
     txtNoOfMonths(intIndx).Left = txtNoOfMonths(intIndx - 1).Left
     txtNoOfMonths(intIndx).Container = pctInner
     txtNoOfMonths(intIndx) = ""
     txtNoOfMonths(intIndx).TabIndex = txtWarrStDtlDate(intIndx).TabIndex + 1
     txtNoOfMonths(intIndx).Visible = True

Load txtWarrEndDate(intIndx)
     txtWarrEndDate(intIndx).Top = txtWarrEndDate(intIndx - 1).Top + txtWarrEndDate(intIndx - 1).Height
     txtWarrEndDate(intIndx).Left = txtWarrEndDate(intIndx - 1).Left
     txtWarrEndDate(intIndx).Container = pctInner
     txtWarrEndDate(intIndx) = ""
     txtWarrEndDate(intIndx).TabIndex = txtNoOfMonths(intIndx).TabIndex + 1
     txtWarrEndDate(intIndx).Visible = True
     
Load lblDelete(intIndx)
     lblDelete(intIndx).FontSize = 10
     lblDelete(intIndx).FontBold = True
     lblDelete(intIndx).Top = lblDelete(intIndx - 1).Top + txtSunSrNo(intIndx - 1).Height
     lblDelete(intIndx).Left = lblDelete(intIndx - 1).Left
     lblDelete(intIndx).Container = pctInner
     lblDelete(intIndx).Visible = True

Load lblAdd(intIndx)
     lblAdd(intIndx).FontSize = 10
     lblAdd(intIndx).FontBold = True
     lblAdd(intIndx).Top = lblAdd(intIndx - 1).Top + txtSunSrNo(intIndx - 1).Height
     lblAdd(intIndx).Left = lblAdd(intIndx - 1).Left
     lblAdd(intIndx).Container = pctInner
     lblAdd(intIndx).Visible = True
        
     txtSunSrNo(0) = 1
     txtSunSrNo(intIndx) = intIndx + 1
     pctInner.Height = txtSunSrNo(intIndx).Top + txtSunSrNo(intIndx).Height

If pctInner.Height > pctOuter.Height Then
   VScrollBilling.Max = pctInner.Height - pctOuter.Height
End If
End Function

Private Function doRemoveCntrl()
Dim iLoop As Integer

    txtSunSrNo(0) = ""
    txtServType(0) = ""
    txtWarrStDtlDate(0) = ""
    txtNoOfMonths(0) = ""
    txtWarrEndDate(0) = ""
    
    If txtSunSrNo.count > 1 Then
       For iLoop = 1 To txtSunSrNo.count - 1
           Unload txtSunSrNo(iLoop)
           Unload txtServType(iLoop)
           Unload txtWarrStDtlDate(iLoop)
           Unload txtNoOfMonths(iLoop)
           Unload txtWarrEndDate(iLoop)
           Unload imgHelpSevType(iLoop)
           Unload lblAdd(iLoop)
           Unload lblDelete(iLoop)
       Next iLoop
    End If
    pctInner.Height = txtSunSrNo(0).Height
    VScrollBilling.Height = txtSunSrNo(0).Height
    pctInner.Top = 0

End Function

Private Function doDeleteFlexCol(introw As Integer)
Dim intDelRows As Integer
Dim intRows As Integer
Dim iLoop As Integer
intRows = msfEntryDtl.Rows
    
    If MsgBox("Do U Want To Delete The Record", vbQuestion + vbYesNo) = vbYes Then

       If intRows > introw Then
          With msfEntryDtl
               For iLoop = introw To intRows - 2
                    .TextMatrix(iLoop, 0) = .TextMatrix(iLoop + 1, 0)
                    .TextMatrix(iLoop, 1) = .TextMatrix(iLoop + 1, 1)
                    .TextMatrix(iLoop, 2) = .TextMatrix(iLoop + 1, 2)
                    .TextMatrix(iLoop, 3) = .TextMatrix(iLoop + 1, 3)
                    .TextMatrix(iLoop, 5) = .TextMatrix(iLoop + 1, 5)
                    .TextMatrix(iLoop, 6) = .TextMatrix(iLoop + 1, 6)
                    .TextMatrix(iLoop, 7) = .TextMatrix(iLoop + 1, 7)
                    .TextMatrix(iLoop, 8) = .TextMatrix(iLoop + 1, 8)
                    .TextMatrix(iLoop, 9) = .TextMatrix(iLoop + 1, 9)
                    .TextMatrix(iLoop, 4) = .TextMatrix(iLoop + 1, 4)
                    .TextMatrix(iLoop, 10) = .TextMatrix(iLoop + 1, 10)
                    .TextMatrix(iLoop, 11) = .TextMatrix(iLoop + 1, 11)
                    .TextMatrix(iLoop, 12) = .TextMatrix(iLoop + 1, 12)
                    .TextMatrix(iLoop, 13) = .TextMatrix(iLoop + 1, 13)
                    .TextMatrix(iLoop, 14) = .TextMatrix(iLoop + 1, 14)
                    .TextMatrix(iLoop, 15) = .TextMatrix(iLoop + 1, 15)
                    .TextMatrix(iLoop, 16) = .TextMatrix(iLoop + 1, 16)
                    .TextMatrix(iLoop, 17) = .TextMatrix(iLoop + 1, 17)
                    .TextMatrix(iLoop, 18) = .TextMatrix(iLoop + 1, 18)
                    .TextMatrix(iLoop, 19) = .TextMatrix(iLoop + 1, 19)
                    .TextMatrix(iLoop, 20) = .TextMatrix(iLoop + 1, 20)
                    .TextMatrix(iLoop, 21) = .TextMatrix(iLoop + 1, 21)
                    .TextMatrix(iLoop, 22) = .TextMatrix(iLoop + 1, 22)
                    .TextMatrix(iLoop, 23) = .TextMatrix(iLoop + 1, 23)
                    
                    .TextMatrix(iLoop, 24) = .TextMatrix(iLoop + 1, 24)
                    .TextMatrix(iLoop, 25) = .TextMatrix(iLoop + 1, 25)
                    .TextMatrix(iLoop, 26) = .TextMatrix(iLoop + 1, 26)
                    .TextMatrix(iLoop, 27) = .TextMatrix(iLoop + 1, 27)
                    .TextMatrix(iLoop, 28) = .TextMatrix(iLoop + 1, 28)
                    .TextMatrix(iLoop, 29) = .TextMatrix(iLoop + 1, 29)
                    .TextMatrix(iLoop, 30) = .TextMatrix(iLoop + 1, 30)
                    .TextMatrix(iLoop, 31) = .TextMatrix(iLoop + 1, 31)
                    .TextMatrix(iLoop, 32) = .TextMatrix(iLoop + 1, 32)
                    .TextMatrix(iLoop, 33) = .TextMatrix(iLoop + 1, 33)
                     .TextMatrix(iLoop, 34) = .TextMatrix(iLoop + 1, 34)
                     .TextMatrix(iLoop, 35) = .TextMatrix(iLoop + 1, 35)
                     .TextMatrix(iLoop, 36) = .TextMatrix(iLoop + 1, 36)
                     .TextMatrix(iLoop, 37) = .TextMatrix(iLoop + 1, 37)
                        .TextMatrix(iLoop, 38) = .TextMatrix(iLoop + 1, 38)
                        .TextMatrix(iLoop, 39) = .TextMatrix(iLoop + 1, 39)
                         .TextMatrix(iLoop, 40) = .TextMatrix(iLoop + 1, 40)
'                    .TextMatrix(iLoop, 34) = .TextMatrix(iLoop + 1, 34)
                    
               Next iLoop
           End With
       End If
       msfEntryDtl.Rows = msfEntryDtl.Rows - 1
    End If

End Function

Private Function doLoadOption()
Dim lstItem  As ListItem
lvwInstallation.ListItems.Clear

If optall.Value = True Then adrsCustomer.Filter = ""
If optPending.Value = True Then adrsCustomer.Filter = "T_Status = 'P'"
If optCompleted.Value = True Then adrsCustomer.Filter = "T_Status = 'C'"

If adrsCustomer.RecordCount > 0 Then
   adrsCustomer.MoveFirst
   Do Until adrsCustomer.EOF
      With lvwInstallation
           Set lstItem = .ListItems.Add(, , adrsCustomer.AbsolutePosition)
           If Not IsNull(adrsCustomer("T_CustName")) Then lstItem.SubItems(1) = adrsCustomer("T_CustName")
           If Not IsNull(adrsCustomer("CustArea")) Then lstItem.SubItems(2) = adrsCustomer("CustArea")
           If Not IsNull(adrsCustomer("SuppLoc")) Then lstItem.SubItems(3) = adrsCustomer("SuppLoc")
           If Not IsNull(adrsCustomer("T_ICNo")) Then lstItem.SubItems(4) = adrsCustomer("T_ICNo")
           If Not IsNull(adrsCustomer("OrgArea")) Then lstItem.SubItems(5) = adrsCustomer("OrgArea")
           If Not IsNull(adrsCustomer("T_OENO")) Then lstItem.SubItems(6) = adrsCustomer("T_OENO")
           If Not IsNull(adrsCustomer("T_BrOENo")) Then lstItem.SubItems(7) = adrsCustomer("T_BrOENo")
           If Not IsNull(adrsCustomer("status")) Then
           If adrsCustomer("status") = "N" Then lstItem.SubItems(8) = "Active"
           If adrsCustomer("status") = "CAN" Then lstItem.SubItems(8) = "Cancelled"
           End If
           If Not IsNull(adrsCustomer("t_pono")) Then lstItem.SubItems(9) = adrsCustomer("t_pono")
           adrsCustomer.MoveNext
           
      End With
   Loop
End If
Set lstItem = Nothing
End Function


Private Sub optAll_Click()
    Call doLoadOption
End Sub

Private Sub optCompleted_Click()
    Call doLoadOption
End Sub

Private Sub optPending_Click()
    Call doLoadOption
End Sub

Private Sub txtAddress_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

'Private Sub txtAmcContractNumber_KeyDown(KeyCode As Integer, Shift As Integer)
'    Call doCtrlKdn(KeyCode, Shift)
'End Sub

Private Sub txtAmcValue_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtAmcValue_KeyPress(KeyAscii As Integer)
    'Call doNumControl(KeyAscii, txtAmcValue)
End Sub

Private Sub txtArea_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtbranchOeNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtChangeAmcValue_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtChangeOlsrRefNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtChangeSalePrice_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCommitDate_KeyDown(KeyCode As Integer, Shift As Integer)
  Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCommitDate_LostFocus()
    If Trim(txtCommitDate) <> "" Then
       If IsDate(Trim(txtCommitDate)) = False Then
          Call doMsgDisplay("ASSL4004")
          If txtCommitDate.Enabled = True Then txtCommitDate.SetFocus
          Exit Sub
       End If
       txtCommitDate = Format(txtCommitDate, "dd/MMM/yyyy")
    End If
End Sub

Private Sub txtConfig_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtConfiguration_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCstArea_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCstArea_Validate(Cancel As Boolean)
    If Trim(txtCstArea) <> "" Then Call doSelArea(False, txtCstArea)
End Sub

Private Sub txtCstDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCstDept_Validate(Cancel As Boolean)
    'If Trim(txtCstDept) <> "" Then Call doSelDept(False, txtCstDept)
End Sub

Private Sub txtCustArea_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustArea_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 Then lblCustArea.Tag = ""
End Sub

Private Sub txtCustArea_Validate(Cancel As Boolean)
    If Trim(txtCustArea) <> "" Then Call doSelArea(False, txtCustArea)
End Sub

Private Sub txtCustDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustDept_KeyPress(KeyAscii As Integer)
   ' If KeyAscii <> 13 Then lblCustDept.Tag = ""
End Sub

Private Sub txtCustDept_Validate(Cancel As Boolean)
   ' If Trim(txtCustDept) <> "" Then Call doSelDept(False, txtCustDept)
End Sub

Private Sub txtCustomer_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    
    If KeyCode = vbKeyReturn Then Call doLoadData

    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Function doLoadData(Optional strCon As String)

Dim lstItem  As ListItem
Dim strsql As String
Set adrsCustomer = Nothing

    If strCon = "" Then
       If Trim(txtCustomer(0)) = "" And Trim(txtCustomer(1)) = "" And Trim(txtCustomer(2)) = "" And Trim(txtCustomer(3)) = "" Then
          txtCustomer(0).SetFocus
          Exit Function
       End If
    End If
    strsql = " Select distinct a.t_pono,a.T_ICNo,a.D_InstallDate,a.T_CustCode,a.T_AreaCode,a.T_Status, " & _
            " b.T_CustName,c.T_AName as SuppLoc,d.T_AreaName as CustArea ,a.T_OENO, a.T_BrOENo, " & _
            " e.T_AName as OrgArea,f.T_conflag as status FROM Tbl_installation as a, tbl_CustName as b, " & _
            " tbl_Area as c,tbl_CustArea as d , tbl_Area as e,Tbl_installation_OldConfiguration as f  " & _
            " WHERE  a.T_CustCode = b.T_CustCode  AND a.T_supAreaCode = c.T_sourceid  AND  " & _
            " a.T_AreaCode = d.T_AreaCode and f.t_conflag in('N','CAN')And a.T_orgAreaCode = e.T_sourceid and f.n_recordid = a.n_recordid "
            
            'strsql = strsql & "union "
            
            'strsql = strsql & " Select distinct a.t_pono,a.T_ICNo,a.D_InstallDate,a.T_CustCode,a.T_AreaCode,a.T_Status, " & _
            " b.T_CustName,c.T_AName as SuppLoc,d.T_AreaName as CustArea ,a.T_OENO, a.T_BrOENo, " & _
            " e.T_AName as OrgArea,'' as status FROM Tbl_installation as a, tbl_CustName as b, " & _
            " tbl_Area as c,tbl_CustArea as d , tbl_Area as e,Tbl_installation_OldConfiguration as f  " & _
            " WHERE  a.T_CustCode = b.T_CustCode  AND a.T_supAreaCode = c.T_sourceid  AND  " & _
            " a.T_AreaCode = d.T_AreaCode And a.T_orgAreaCode = e.T_sourceid  and a.n_recordid<>f.n_recordid  and a.n_recordid not in(select n_recordid from tbl_installation_oldconfiguration) "
            

    If Trim(txtCustomer(0)) <> "" And Trim(txtCustomer(0)) <> "0" Then
       strsql = strsql & " And b.T_CustName like '" & Trim(txtCustomer(0)) & "%' "
    End If
    
    If Trim(txtCustomer(1)) <> "" Then
       strsql = strsql & " And a.T_OENO like '" & Trim(txtCustomer(1)) & "%' "
    End If
         
    If Trim(txtCustomer(2)) <> "" Then
       strsql = strsql & " And a.T_ICNo like '" & Trim(txtCustomer(2)) & "%' "
    End If
    
    If Trim(txtCustomer(3)) <> "" Then
       strsql = strsql & " And a.T_BrOENo like '" & Trim(txtCustomer(3)) & "%' "
    End If

    If strCon <> "" Then strsql = strsql & " And a.D_InstallDate = " & glblDateConnect & Format(glblServerDate, "yyyy-MM-dd") & glblDateConnect & ""
    
strsql = strsql & " Order By b.T_CustName"

Call doSqlSelect(strsql, adrsCustomer)

If optall.Value = True Then adrsCustomer.Filter = ""
If optPending.Value = True Then adrsCustomer.Filter = "T_Status = 'P'"
If optCompleted.Value = True Then adrsCustomer.Filter = "T_Status = 'C'"

lvwInstallation.ListItems.Clear
If adrsCustomer.RecordCount > 0 Then
   adrsCustomer.MoveFirst
   Do Until adrsCustomer.EOF
      With lvwInstallation
           Set lstItem = .ListItems.Add(, , adrsCustomer.AbsolutePosition)
           If Not IsNull(adrsCustomer("T_CustName")) Then lstItem.SubItems(1) = adrsCustomer("T_CustName")
           If Not IsNull(adrsCustomer("CustArea")) Then lstItem.SubItems(2) = adrsCustomer("CustArea")
           If Not IsNull(adrsCustomer("SuppLoc")) Then lstItem.SubItems(3) = adrsCustomer("SuppLoc")
           If Not IsNull(adrsCustomer("T_ICNo")) Then lstItem.SubItems(4) = adrsCustomer("T_ICNo")
           If Not IsNull(adrsCustomer("OrgArea")) Then lstItem.SubItems(5) = adrsCustomer("OrgArea")
           If Not IsNull(adrsCustomer("T_OENO")) Then lstItem.SubItems(6) = adrsCustomer("T_OENO")
           If Not IsNull(adrsCustomer("T_BrOENo")) Then lstItem.SubItems(7) = adrsCustomer("T_BrOENo")
           If Not IsNull(adrsCustomer("status")) Then
           If adrsCustomer("status") = "N" Then lstItem.SubItems(8) = "Active"
           If adrsCustomer("status") = "CAN" Then lstItem.SubItems(8) = "Cancelled"
            
           End If
            If Not IsNull(adrsCustomer("t_pono")) Then lstItem.SubItems(9) = adrsCustomer("t_pono")

           adrsCustomer.MoveNext
           
      End With
   Loop
'Else
'   Call doMsgDisplay("ASSL2006")
End If
Set lstItem = Nothing
End Function

Private Sub txtCustomerName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtDespatchedDt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtDespatchedDt_LostFocus()
    If Trim(txtDespatchedDt) <> "" Then
       If IsDate(Trim(txtDespatchedDt)) = False Then
          Call doMsgDisplay("ASSL4004")
          If txtDespatchedDt.Enabled = True Then txtDespatchedDt.SetFocus
          Exit Sub
       End If
    End If
End Sub

Private Sub txtDespatchedFrom_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtDespatchedFrom_Validate(Cancel As Boolean)
    If Trim(txtDespatchedFrom) <> "" Then Call doSelDesLoc(False, txtDespatchedFrom)
End Sub

Private Sub txtDespatchedLoc_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtDespatchedLoc_Validate(Cancel As Boolean)
    If Trim(txtDespatchedLoc) <> "" Then Call doSelDesLoc(False, txtDespatchedLoc)
End Sub

Private Sub txtDespatchedOn_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtDespatchedOn_LostFocus()
    If Trim(txtDespatchedOn) <> "" Then
       If IsDate(Trim(txtDespatchedOn)) = False Then
          Call doMsgDisplay("ASSL4004")
          If txtDespatchedOn.Enabled = True Then txtDespatchedOn.SetFocus
          Exit Sub
       End If
    End If
End Sub

Private Sub txtDtlReason_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtHostId_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtInsAdd_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtInsArea_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtInsArea_Validate(Cancel As Boolean)
    If Trim(txtInsArea) <> "" Then Call doSelArea(False, txtInsArea)
End Sub

Private Sub txtInsDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtInsDept_Validate(Cancel As Boolean)
   ' If Trim(txtInsDept) <> "" Then Call doSelDept(False, txtInsDept)
End Sub

Private Sub txtInstAddress_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtInstEndDt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtInstno_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtInstStDt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtInstStDt_LostFocus()
Dim dtEndMonth As Date

    If Trim(txtInstStDt) <> "" Then
       If IsDate(Trim(txtInstStDt)) = False Then
          Call doMsgDisplay("ASSL4004")
          If txtInstStDt.Enabled = True Then txtInstStDt.SetFocus
          Exit Sub
       End If
       txtInstStDt = Format(txtInstStDt, "dd/MMM/yyyy")
       txtReason = ""
    Else
       txtInstEndDt = ""
'       txtmths = ""
    End If
   
   If Val(txtmths) > 0 And Trim(txtInstStDt) <> "" Then
      dtEndMonth = DateAdd("m", Val(txtmths), txtInstStDt)
      dtEndMonth = DateAdd("d", -1, dtEndMonth)
      txtInstEndDt = Format(dtEndMonth, "dd/MMM/yyyy")
    ElseIf Val(txtmths) = 0 And Trim(txtInstStDt) <> "" Then
      txtInstEndDt = Format(txtInstStDt, "dd/MMM/yyyy")
    End If
    
End Sub

Private Sub txtInvNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtInvoiceNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtMachineNumber_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtMcNumber_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtMonths_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtMonths_KeyPress(KeyAscii As Integer)
    Call doMonthNumControl(KeyAscii, txtmths)
'    If Trim(txtWarrStDate) = "" Then
'       KeyAscii = 0
'       Call doMsgDisplay("ASSL9999", "Enter The Warranty Start Date")
'       If txtWarrStDate.Enabled = True Then txtWarrStDate.SetFocus
'    End If
End Sub

Private Sub txtMonths_LostFocus()
Dim dtEndMonth As Date
If IsDate(txtWarrStDate) Then
    If Val(txtMonths) > 0 And txtWarrStDate <> "" Then
       dtEndMonth = DateAdd("m", Val(txtMonths), txtWarrStDate)
       dtEndMonth = DateAdd("d", -1, dtEndMonth)
       txtWarrantyEndDt = Format(dtEndMonth, "dd/MMM/yyyy")
    ElseIf Val(txtMonths) = 0 And txtWarrStDate <> "" Then
       txtWarrantyEndDt = Format(txtWarrStDate, "dd/MMM/yyyy")
    End If
  End If
End Sub

Private Sub txtmths_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtmths_KeyPress(KeyAscii As Integer)
    Call doMonthNumControl(KeyAscii, txtmths)
'    If Trim(txtInstStDt) = "" And KeyAscii <> 0 Then
'       KeyAscii = 0
'       Call doMsgDisplay("ASSL9999", "Enter The Warranty Start Date")
'       If txtInstStDt.Enabled = True Then txtInstStDt.SetFocus
'    End If
    
End Sub

Private Sub txtmths_LostFocus()
Dim dtEndMonth As Date
    If Val(txtmths) > 0 And txtInstStDt <> "" Then
       dtEndMonth = DateAdd("m", Val(txtmths), txtInstStDt)
       dtEndMonth = DateAdd("d", -1, dtEndMonth)
       txtInstEndDt = Format(dtEndMonth, "dd/MMM/yyyy")
    ElseIf Val(txtmths) = 0 And txtInstStDt <> "" Then
       txtInstEndDt = Format(txtInstStDt, "dd/MMM/yyyy")
    End If
End Sub

Private Sub txtNoOfMonths_KeyPress(Index As Integer, KeyAscii As Integer)
Dim iLoop As Integer

    Call doMonthNumControl(KeyAscii, txtmths)
    If Val(txtsunmonths) = 0 Then
       KeyAscii = 0
       Call doMsgDisplay("ASSL9999", "Enter No Of Months")
       If txtsunmonths.Enabled = True Then txtsunmonths.SetFocus
       Exit Sub
    End If
    If Index < txtSunSrNo.count - 1 Then
       For iLoop = Index + 1 To txtSunSrNo.count - 1
           Call doDelCntrl(Index + 1)
       Next iLoop
    End If
    
End Sub

Private Sub txtNoOfMonths_LostFocus(Index As Integer)
Dim intMonthCount As Integer
Dim iLoop As Integer
Dim dtEndMonth As Date
        
    For iLoop = 0 To txtSunSrNo.count - 1
        intMonthCount = intMonthCount + Val(txtNoOfMonths(iLoop))
    Next iLoop
    
    If Val(txtNoOfMonths(Index)) > 0 Then
       If intMonthCount > Val(txtsunmonths) Then
          Call doMsgDisplay("ASSL9999", "Total Warranty Period Should Not Be Greater Than  " & Val(txtsunmonths))
          If txtNoOfMonths(txtSunSrNo.count - 1).Enabled = True Then txtNoOfMonths(txtSunSrNo.count - 1).SetFocus
          Exit Sub
       End If
       dtEndMonth = DateAdd("m", Val(txtNoOfMonths(Index)), txtWarrStDtlDate(Index))
       dtEndMonth = DateAdd("d", -1, dtEndMonth)
       txtWarrEndDate(Index) = Format(dtEndMonth, "dd/MMM/yyyy")
       
       
    End If
End Sub

Private Sub txtOeNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtOlsrRefNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtOrderValue_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtOrgLoc_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtOrgLoc_Validate(Cancel As Boolean)
     If Trim(txtOrgLoc) <> "" Then Call doSellocation(False, txtOrgLoc)
End Sub

Private Sub txtPrdMak_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtPrdMak_KeyPress(KeyAscii As Integer)
    txtPrdMdl = ""
End Sub

Private Sub txtPrdMake_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtPrdMake_KeyPress(KeyAscii As Integer)
    txtPrdModel = ""
End Sub

Private Sub txtPrdMake_Validate(Cancel As Boolean)
    If Trim(txtPrdMake) <> "" Then Call doSelMake(False, txtPrdMake)
End Sub

Private Sub txtPrdMdl_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtPrdMdl_Validate(Cancel As Boolean)
     If Trim(txtPrdMdl) <> "" Then Call doSelDtlModel(False)
End Sub

Private Sub txtPrdModel_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtPrdModel_Validate(Cancel As Boolean)
    If Trim(txtPrdModel) <> "" Then Call doSelModel(False)
End Sub

Private Sub txtPrdTyp_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtPrdTyp_KeyPress(KeyAscii As Integer)
    txtPrdMdl = ""
End Sub

Private Sub txtPrdTyp_Validate(Cancel As Boolean)
    If Trim(txtPrdTyp) <> "" Then Call doSelDtlType(False)
End Sub

Private Sub txtPrdType_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtPrdType_KeyPress(KeyAscii As Integer)
    txtPrdModel = ""
End Sub

Private Sub txtPrdType_Validate(Cancel As Boolean)
    If Trim(txtPrdType) <> "" Then Call doSelType(False)
End Sub

Private Sub txtPrdMak_Change()
    If Trim(txtPrdMak) <> "" Then Call doSelMake(False, txtPrdMak)
End Sub

Private Sub txtProdMake_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtProdModel_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtProdModel_Validate(Cancel As Boolean)
    If Trim(txtProdModel) <> "" Then Call doSelSunModel(False)
End Sub

Private Sub txtProdType_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtProdType_Validate(Cancel As Boolean)
      If Trim(txtProdType) <> "" Then Call doSelSunType(False)
End Sub

Private Sub txtProductCat_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtQty_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtQty_KeyPress(KeyAscii As Integer)
    Call doMonthNumControl(KeyAscii, txtQty)
End Sub

Private Sub txtQuantity_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtReason_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSalePrice_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSalePrice_KeyPress(KeyAscii As Integer)
    Call doNumControl(KeyAscii, txtSalePrice)
End Sub

Private Sub txtsearch_Change()
    Call doSelCustomer
End Sub

Private Sub txtsearch_KeyDown(KeyCode As Integer, Shift As Integer)
    'Call doCtrlKdn(KeyCode, Shift)
    If KeyCode = 13 And lstCommon.Enabled = True Then lstCommon.SetFocus
End Sub

Private Sub txtServicePack_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtServicePack1_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtServType_Validate(Index As Integer, Cancel As Boolean)
    If Trim(txtServType(Index)) <> "" Then Call doSelSerType(False, Index)
End Sub

Private Sub txtSlaRemarks_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSpecialCommitment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSunAMCValue_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSunAMCValue_KeyPress(KeyAscii As Integer)
    'Call doNumControl(KeyAscii, txtSunAMCValue)
End Sub

Private Sub txtSunCarryIn_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSunConfig_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSunDespLoc_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSunDespLoc_Validate(Cancel As Boolean)
    If Trim(txtSunDespLoc) <> "" Then Call doSelDesLoc(False, txtSunDespLoc)
End Sub

Private Sub txtSunDespOn_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSunDespOn_LostFocus()
    If Trim(txtSunDespOn) <> "" Then
       If IsDate(Trim(txtSunDespOn)) = False Then
          Call doMsgDisplay("ASSL4004")
          If txtSunDespOn.Enabled = True Then txtSunDespOn.SetFocus
          Exit Sub
       End If
    End If
End Sub

Private Sub txtSunHostId_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSunInsType_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSunInvNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSunLocal_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSunMcNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtsunmonths_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtsunmonths_KeyPress(KeyAscii As Integer)
    Call doMonthNumControl(KeyAscii, txtmths)
    Call doRemoveCntrl
'    If Trim(txtSunWarrStDate) = "" And KeyAscii <> 8 And KeyAscii <> 13 Then
'       KeyAscii = 0
'       Call doMsgDisplay("ASSL9999", "Enter The Warranty Start Date")
'       If txtSunWarrStDate.Enabled = True Then txtSunWarrStDate.SetFocus
'    End If
    
    txtSunSrNo(0) = 1
    If Trim(txtSunWarrStDate) <> "" Then txtWarrStDtlDate(0) = Format(txtSunWarrStDate, "dd/MMM/yyyy")
End Sub

Private Sub txtsunmonths_LostFocus()
    Dim dtEndMonth As Date
    If Val(txtsunmonths) > 0 And Trim(txtSunWarrStDate) <> "" Then
       dtEndMonth = DateAdd("m", Val(txtsunmonths), txtSunWarrStDate)
       dtEndMonth = DateAdd("d", -1, dtEndMonth)
       txtSunWarrantyEndDate = Format(dtEndMonth, "dd/MMM/yyyy")
    End If
End Sub

Private Sub txtSunOlsrRefNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSunQty_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSunReason_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSunSalePrice_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSunServicePack_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSunWarrantyEndDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSunWarrStDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSunWarrStDate_KeyPress(KeyAscii As Integer)
    Call doRemoveCntrl
End Sub

Private Sub txtSunWarrStDate_LostFocus()
Dim dtEndMonth As Date
    If Trim(txtSunWarrStDate) <> "" Then
       If IsDate(Trim(txtSunWarrStDate)) = False Then
          Call doMsgDisplay("ASSL4004")
          If txtSunWarrStDate.Enabled = True Then txtSunWarrStDate.SetFocus
          Exit Sub
       End If
    End If
    
    If Val(txtsunmonths) > 0 And Trim(txtSunWarrStDate) <> "" Then
       dtEndMonth = DateAdd("m", Val(txtsunmonths), txtSunWarrStDate)
       dtEndMonth = DateAdd("d", -1, dtEndMonth)
       txtSunWarrantyEndDate = Format(dtEndMonth, "dd/MMM/yyyy")
    End If
    
    If Trim(txtSunWarrStDate) <> "" Then
       txtSunWarrStDate = Format(txtSunWarrStDate, "dd/MMM/yyyy")
       txtWarrStDtlDate(0) = Format(txtSunWarrStDate, "dd/MMM/yyyy")
       txtSunReason = ""
    Else
'       txtSunMonths = ""
       txtSunWarrantyEndDate = ""
    End If
    txtSunSrNo(0) = 1
End Sub

Private Sub txtSupLoc_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSupLoc_Validate(Cancel As Boolean)
    If Trim(txtSupLoc) <> "" Then Call doSellocation(False, txtSupLoc)
End Sub

Private Sub doGridSunDtl()
Dim iLoop As Integer
With msfSundtls
     .Clear
     .BackColor = udtscreenInfo.lvwBackColor
     .GridLinesFixed = flexGridFlat
     .Font = glblFontName
     .Rows = 1
     .row = 0
     .RowHeight(0) = 400
     .Cols = 11
     
     For iLoop = 0 To 10
         .Col = iLoop
         .CellBackColor = RGB(255, 255, 200)
         .CellForeColor = RGB(132, 0, 0)
         .CellFontBold = True
         .CellAlignment = flexAlignCenterCenter
     Next
     .Col = 0
     .ColWidth(0) = 0
     .Text = "Record Id"
     
     .Col = 1
     .ColWidth(1) = 0
     .Text = "Config SNo." 'image
     
     .Col = 2
     .ColWidth(2) = 700
     .Text = "Sr No"
         
     .Col = 3
     .ColWidth(3) = 1500
     .Text = "Model "
     
     .Col = 4
     .ColWidth(4) = 1300
     .Text = "M/C Number"
     
     .Col = 5
     .ColWidth(5) = 1300
     .Text = "Host Id"
          
     .Col = 6
     .ColWidth(6) = 1500
     .Text = "Service Type"
     
     .Col = 7
     .ColWidth(7) = 1800
     .Text = "Warr Start Date"
             
     .Col = 8
     .ColWidth(8) = 900
     .Text = "Months"
             
     .Col = 9
     .ColWidth(9) = 2000
     .Text = "Warr End Date"
    
     .Col = 10
     .ColWidth(10) = 3000
     .Text = "Reg.With SUN"
     
End With
End Sub

Private Sub doGridEntrySet()
Dim iLoop As Integer
With msfEntryDtl
     .Clear
     .BackColor = udtscreenInfo.lvwBackColor
     .GridLinesFixed = flexGridFlat
     .Font = glblFontName
     .Rows = 1
     .row = 0
     .RowHeight(0) = 400
     .Cols = 41
     
     For iLoop = 0 To 40
         .Col = iLoop
         .CellBackColor = RGB(255, 255, 200)
         .CellForeColor = RGB(132, 0, 0)
         .CellFontBold = True
         .CellAlignment = flexAlignCenterCenter
     Next
     .Col = 0
     .ColWidth(0) = 0
     .Text = "Config SNo."
     
     .Col = 1
     .ColWidth(1) = 285
     .Text = " " 'image
     
     .Col = 2
     .ColWidth(2) = 1500
     .Text = "Inst Area"
         
     .Col = 3
     .ColWidth(3) = 0
     .Text = "Inst Dept"
     
     .Col = 4
     .ColWidth(4) = 1500
     .Text = "Inst Address"
     
     .Col = 5
     .ColWidth(5) = 0
     .Text = "Product Category"
          
     .Col = 6
     .ColWidth(6) = 0
     .Text = "Product Type"
     
     .Col = 7
     .ColWidth(7) = 0
     .Text = "Make"
             
     .Col = 8
     .ColWidth(8) = 1500
     .Text = "Model"
             
     .Col = 9
     .ColWidth(9) = 2000
     .Text = "Configuration"
             
     .Col = 10
     .ColWidth(10) = 1300
     .Text = "M/C No."
           
     .Col = 11
     .ColWidth(11) = 1200
     .Text = "Unit Price"
            
     .Col = 12
     .ColWidth(12) = 0
     .Text = "AMC Value"
      
     .Col = 13
     .ColWidth(13) = 0
     .Text = "Dollar Value"
            
     .Col = 14
     .ColWidth(14) = 0
     .Text = "Comp/Carryin"
       
     .Col = 15
     .ColWidth(15) = 0
     .Text = "OLSR Ref No"
 
     .Col = 16
     .ColWidth(16) = 1200
     .Text = "Invoice No"
     
     .Col = 17
     .ColWidth(17) = 0
     .Text = "Local Purchase"
     
     .Col = 18
     .ColWidth(18) = 0
     .Text = "Despatched On"

     .Col = 19
     .ColWidth(19) = 0
     .Text = "Despatched From"
     
     .Col = 20
     .ColWidth(20) = 1500
     .Text = "Warr St Date"
     
     .Col = 21
     .ColWidth(21) = 0
     .Text = "No Of Months"

     .Col = 22
     .ColWidth(22) = 1500
     .Text = "Warr End Date"
     
     .Col = 23
     .ColWidth(23) = 1200
     .Text = "Inst Type"
     
     .Col = 24
     .ColWidth(24) = 0
     .Text = "AreACode"
     
     .Col = 25
     .ColWidth(25) = 0
     .Text = "DeptCode"
     
     .Col = 26
     .ColWidth(26) = 0
     .Text = "Host Id"
     
     .Col = 27
     .ColWidth(27) = 0
     .Text = "M/C Rec Id"
     
     .Col = 28
     .ColWidth(28) = 1500
     .Text = "Pending Reason"
     
     .Col = 29
     .ColWidth(29) = 0
     .Text = "ServicePack"

    .Col = 30
     .ColWidth(29) = 1000
     .Text = "Status"
     
     
     .Col = 31
     .ColWidth(31) = 1000
     .Text = "Division"
     
       .Col = 32
     .ColWidth(32) = 1500
     .Text = "Contact Person"
     
       .Col = 33
     .ColWidth(33) = 1500
     .Text = "Phone No"
      .Col = 34
     .ColWidth(34) = 1500
     .Text = "Backline"
     .Col = 35
     .ColWidth(35) = 1500
     .Text = "OEM/Vendor "
     .Col = 36
     .ColWidth(36) = 1500
     .Text = "OEM/Vendor Ref No."
'     .Col = 37
'     .ColWidth(27) = 1500
'     .Text = "OEM/Vendor Helpline No."
'
     .Col = 37
     .ColWidth(37) = 1500
     .Text = "Service Pack End date"
     .Col = 38
     .ColWidth(38) = 1500
     .Text = "EDD"
     .Col = 39
     .ColWidth(39) = 1000
     .Text = "CHD"
     .Col = 40
     .ColWidth(40) = 1000
     .Text = "Invoice Date"
'     .Col = 2
'     .Row = 1
''     pctModify.Picture = mdifrmCSMS.imlClaspAction.ListImages("HelpButton").Picture
''     pctModify.Height = .CellHeight
''     pctModify.Width = 285
''
''     pctModify.Top = .Top + .CellTop
''     pctModify.Left = .Left '+ .CellLeft
'     Set msfEntryDtl.CellPicture = LoadPicture(App.Path & "\PIC\Help.bmp")

     
End With
End Sub
Private Sub txtphno_KeyDown(KeyCode As Integer, Shift As Integer)
Call doCtrlKdn(KeyCode, Shift)

End Sub

Private Sub txtphno_KeyPress(KeyAscii As Integer)
If KeyAscii = 46 Then
KeyAscii = 0
Exit Sub
End If
If KeyAscii = 44 Then
Exit Sub
End If
Call doNumControl(KeyAscii, txtphno)
End Sub
 Private Sub txtPhone_KeyDown(KeyCode As Integer, Shift As Integer)
Call doCtrlKdn(KeyCode, Shift)

End Sub

Private Sub txtphone_KeyPress(KeyAscii As Integer)
If KeyAscii = 46 Then
KeyAscii = 0
Exit Sub
End If
If KeyAscii = 44 Then
Exit Sub
End If
Call doNumControl(KeyAscii, txtphone)
End Sub
Private Sub tPhn_KeyDown(KeyCode As Integer, Shift As Integer)
Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub tPhn_KeyPress(KeyAscii As Integer)
If KeyAscii = 46 Then
KeyAscii = 0
Exit Sub
End If
If KeyAscii = 44 Then
Exit Sub
End If
Call doNumControl(KeyAscii, tphn)
End Sub

Private Sub txtWarrantyEndDt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtWarrStDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtWarrStDate_LostFocus()
Dim dtEndMonth As Date
    If Trim(txtWarrStDate) <> "" Then
       If IsDate(Trim(txtWarrStDate)) = False Then
          Call doMsgDisplay("ASSL4004")
          If txtWarrStDate.Enabled = True Then txtWarrStDate.SetFocus
          Exit Sub
       End If
       txtDtlReason = ""
    Else
'       txtMonths = ""
       txtWarrantyEndDt = ""
    End If
    
    If Val(txtMonths) > 0 And Trim(txtWarrStDate) <> "" Then
       dtEndMonth = DateAdd("m", Val(txtMonths), txtWarrStDate)
       dtEndMonth = DateAdd("d", -1, dtEndMonth)
       txtWarrantyEndDt = Format(dtEndMonth, "dd/MMM/yyyy")
    ElseIf Val(txtMonths) = 0 And Trim(txtWarrStDate) <> "" Then
       txtWarrantyEndDt = Format(txtWarrStDate, "dd/MMM/yyyy")
    End If
    
End Sub

Private Sub OEcheck()
Dim adrsOE As New ADODB.Recordset
Dim strsql As String
Dim flg As Integer

     strsql = "select * from tbl_installation where T_OENO = '" & Trim(txtoeno) & "'  and T_supAreaCode = '" & Trim(lblSuppLoc.Tag) & "' "
   Call doSqlSelect(strsql, adrsOE)
   If adrsOE.RecordCount > 0 Then
   flg = MsgBox("The OE No" & Trim(txtoeno) & " Already exists for the supporting Location " & txtSupLoc & " Do you want to continue", vbYesNo)
   If flg = 7 Then
   txtSupLoc = ""
   txtSupLoc.SetFocus
   Exit Sub
   ElseIf flg = 6 Then
   cboResponse.SetFocus
   End If
   End If
End Sub
