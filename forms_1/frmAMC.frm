VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmAMC 
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   8385
   ClientLeft      =   60
   ClientTop       =   345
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
   ScaleHeight     =   8385
   ScaleWidth      =   11970
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraSun 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   7215
      Left            =   240
      TabIndex        =   137
      Top             =   480
      Visible         =   0   'False
      Width           =   11295
      Begin VB.ComboBox cmb_resl2 
         Height          =   315
         ItemData        =   "frmAMC.frx":0000
         Left            =   3000
         List            =   "frmAMC.frx":000A
         TabIndex        =   248
         Top             =   2640
         Width           =   735
      End
      Begin VB.ComboBox cmb_resp2 
         Height          =   315
         ItemData        =   "frmAMC.frx":0017
         Left            =   1320
         List            =   "frmAMC.frx":0021
         TabIndex        =   247
         Top             =   2640
         Width           =   735
      End
      Begin VB.ComboBox drp_chd2 
         Height          =   315
         ItemData        =   "frmAMC.frx":002E
         Left            =   7680
         List            =   "frmAMC.frx":0038
         Style           =   2  'Dropdown List
         TabIndex        =   240
         Top             =   2280
         Width           =   1095
      End
      Begin VB.ComboBox cmb_sla2 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   4200
         Style           =   2  'Dropdown List
         TabIndex        =   231
         ToolTipText     =   "Select Mode Of Payment"
         Top             =   2640
         Width           =   1815
      End
      Begin VB.TextBox txt_enddt2 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7200
         MaxLength       =   30
         TabIndex        =   219
         Top             =   3120
         Width           =   1335
      End
      Begin VB.TextBox txt_oemhelpline2 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   8040
         MaxLength       =   15
         TabIndex        =   213
         Top             =   3480
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox txt_oemrefno2 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   4560
         MaxLength       =   30
         TabIndex        =   212
         Top             =   3120
         Width           =   1335
      End
      Begin VB.TextBox txt_oemvendor2 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1200
         MaxLength       =   50
         TabIndex        =   211
         Top             =   3120
         Width           =   1335
      End
      Begin VB.ComboBox cbo_backln2 
         Height          =   315
         ItemData        =   "frmAMC.frx":0045
         Left            =   10200
         List            =   "frmAMC.frx":004F
         TabIndex        =   209
         Top             =   2640
         Width           =   1095
      End
      Begin VB.TextBox qty 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7320
         MaxLength       =   50
         TabIndex        =   206
         Text            =   "1"
         Top             =   2640
         Width           =   1095
      End
      Begin VB.OptionButton Option5 
         Caption         =   "GSD"
         Height          =   255
         Left            =   9360
         TabIndex        =   191
         Top             =   2235
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.OptionButton Option6 
         Caption         =   "ESD"
         Height          =   255
         Left            =   10320
         TabIndex        =   190
         Top             =   2235
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtSunBillArea 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7680
         MaxLength       =   50
         TabIndex        =   69
         Tag             =   "Billing Location"
         Top             =   240
         Width           =   3120
      End
      Begin VB.TextBox txtAMC 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   4920
         MaxLength       =   50
         TabIndex        =   81
         Tag             =   "AMC Value"
         Top             =   2280
         Visible         =   0   'False
         Width           =   1680
      End
      Begin VB.ComboBox cboAMCTyp 
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   2160
         Style           =   2  'Dropdown List
         TabIndex        =   80
         Top             =   2220
         Width           =   1575
      End
      Begin VB.CommandButton cmdSunCancel 
         Appearance      =   0  'Flat
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   255
         Left            =   9960
         Style           =   1  'Graphical
         TabIndex        =   88
         Top             =   6240
         Width           =   1095
      End
      Begin VB.CommandButton cmdSunOk 
         Caption         =   "Ok"
         Height          =   255
         Left            =   8880
         Style           =   1  'Graphical
         TabIndex        =   87
         Top             =   6240
         Width           =   1095
      End
      Begin VB.TextBox txtPrdtConfig 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7680
         MaxLength       =   70
         TabIndex        =   77
         Top             =   1560
         Width           =   3375
      End
      Begin VB.TextBox txtMachineNo 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   78
         ToolTipText     =   "Maximum Length 50"
         Top             =   1890
         Width           =   3480
      End
      Begin VB.TextBox txtCustrArea 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   70
         Top             =   575
         Width           =   3240
      End
      Begin VB.TextBox txtCustrAdd 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   200
         TabIndex        =   72
         Tag             =   "Customer Address"
         Top             =   900
         Width           =   3495
      End
      Begin VB.TextBox txtSuppArea 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   68
         Tag             =   "Supporting Location"
         Top             =   240
         Width           =   3240
      End
      Begin VB.TextBox txtCustrDept 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7680
         MaxLength       =   50
         TabIndex        =   71
         Top             =   575
         Visible         =   0   'False
         Width           =   3120
      End
      Begin VB.TextBox txtPrdtMake 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   7680
         MaxLength       =   50
         TabIndex        =   75
         ToolTipText     =   "Maximum Length 50"
         Top             =   1230
         Width           =   3360
      End
      Begin VB.TextBox txtPrdtType 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   74
         ToolTipText     =   "Maximum Length 50"
         Top             =   1230
         Width           =   3255
      End
      Begin VB.TextBox txtPrdtModel 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   76
         ToolTipText     =   "Maximum Length 50"
         Top             =   1560
         Width           =   3255
      End
      Begin VB.TextBox txtHostId 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7680
         MaxLength       =   200
         TabIndex        =   79
         Top             =   1890
         Width           =   3375
      End
      Begin VB.PictureBox pctSunOuter 
         Appearance      =   0  'Flat
         ForeColor       =   &H80000008&
         Height          =   2100
         Left            =   240
         ScaleHeight     =   2070
         ScaleWidth      =   10875
         TabIndex        =   138
         Top             =   4080
         Width           =   10905
         Begin VB.PictureBox pctSunInner 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   285
            Left            =   -120
            ScaleHeight     =   285
            ScaleWidth      =   10455
            TabIndex        =   140
            Top             =   0
            Width           =   10455
            Begin VB.TextBox txtCntEndDate 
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
               Left            =   4560
               Locked          =   -1  'True
               MaxLength       =   40
               TabIndex        =   85
               Tag             =   "Quantity"
               Top             =   0
               Width           =   2175
            End
            Begin VB.TextBox txtCntStDtlDate 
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
               TabIndex        =   83
               Tag             =   "Description"
               ToolTipText     =   "Maximum Length 40"
               Top             =   0
               Width           =   2260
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
               TabIndex        =   86
               Tag             =   "Item Code"
               Top             =   0
               Width           =   2895
            End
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
               TabIndex        =   82
               TabStop         =   0   'False
               Top             =   0
               Width           =   495
            End
            Begin VB.TextBox txtsunmonths 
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
               TabIndex        =   84
               Tag             =   "Description"
               ToolTipText     =   "Maximum Length 40"
               Top             =   0
               Width           =   1730
            End
            Begin VB.Label lblSunDelete 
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
               Height          =   165
               Index           =   0
               Left            =   10275
               TabIndex        =   142
               ToolTipText     =   "Click Here To Remove The Item"
               Top             =   60
               Width           =   135
            End
            Begin VB.Label lblSunAdd 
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
               Left            =   9960
               TabIndex        =   141
               ToolTipText     =   "Click Here To Add An Item"
               Top             =   30
               Width           =   195
               WordWrap        =   -1  'True
            End
            Begin VB.Image imgHelpSevType 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Index           =   0
               Left            =   9585
               Stretch         =   -1  'True
               Top             =   0
               Width           =   285
            End
         End
         Begin VB.VScrollBar VScrollSun 
            Height          =   270
            Left            =   10440
            TabIndex        =   139
            Top             =   0
            Width           =   255
         End
      End
      Begin VB.TextBox txtProdCat 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   7680
         MaxLength       =   200
         TabIndex        =   73
         Top             =   900
         Width           =   3375
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "GSD"
         Height          =   195
         Index           =   2
         Left            =   7200
         TabIndex        =   241
         Top             =   2280
         Width           =   390
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   $"frmAMC.frx":005C
         Height          =   195
         Index           =   8
         Left            =   480
         TabIndex        =   228
         Top             =   2640
         Width           =   9570
      End
      Begin VB.Label Label18 
         Caption         =   "Cust.Address                                                                           Product Category"
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   218
         Top             =   960
         Width           =   7455
      End
      Begin VB.Image imgHelpOEMvend2 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2520
         Stretch         =   -1  'True
         Top             =   3120
         Width           =   255
      End
      Begin VB.Label Label18 
         Caption         =   "AMC Type                                                                             Quantity                        Backline"
         Height          =   255
         Index           =   3
         Left            =   1200
         TabIndex        =   215
         Top             =   2280
         Width           =   3255
      End
      Begin VB.Label Label18 
         Caption         =   "OEM/Vendor                           OEM/Vendor Ref No.                            B2B Enddt"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   210
         Top             =   3120
         Width           =   9735
      End
      Begin VB.Image imgHelpSunType 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   5400
         Stretch         =   -1  'True
         Top             =   1230
         Width           =   255
      End
      Begin VB.Image imgHelpSunModel 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   5400
         Stretch         =   -1  'True
         Top             =   1560
         Width           =   255
      End
      Begin VB.Image imgHelpSunBillArea 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   10800
         Stretch         =   -1  'True
         Top             =   240
         Width           =   255
      End
      Begin VB.Label lblprdmodel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Product Model                                                                          Config."
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   150
         Top             =   1605
         Width           =   6255
      End
      Begin VB.Label lblprdtype 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Product Type                                                                           Product Make"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   149
         Top             =   1275
         Width           =   6780
      End
      Begin VB.Label lblCustrArea 
         BackStyle       =   0  'Transparent
         Caption         =   "Customer Area"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   148
         Top             =   600
         Width           =   1575
      End
      Begin VB.Image imgHelpSuppArea 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   5400
         Stretch         =   -1  'True
         Top             =   240
         Width           =   255
      End
      Begin VB.Image imgHelpCustrArea 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   5400
         Stretch         =   -1  'True
         Top             =   570
         Width           =   255
      End
      Begin VB.Image imgHelpCustrDept 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   10800
         Stretch         =   -1  'True
         Top             =   570
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.Label lblCustrDept 
         BackStyle       =   0  'Transparent
         Caption         =   "Customer Dept"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5880
         TabIndex        =   147
         Top             =   590
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.Label lblReq 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "Service Type"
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
         Index           =   2
         Left            =   7680
         TabIndex        =   146
         Top             =   3840
         Width           =   1305
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblReq 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "Contract Start Date"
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
         Index           =   5
         Left            =   840
         TabIndex        =   145
         Top             =   3840
         Width           =   1965
      End
      Begin VB.Label lblReq 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000004&
         Caption         =   "NO Of Months"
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
         Index           =   7
         Left            =   3165
         TabIndex        =   144
         Top             =   3840
         Width           =   1305
      End
      Begin VB.Label lblReq 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   "Contract End Date"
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
         Index           =   9
         Left            =   4560
         TabIndex        =   143
         Top             =   3840
         Width           =   2355
      End
      Begin VB.Label lblSunBillArea 
         BackStyle       =   0  'Transparent
         Caption         =   "Supporting Area                                                                       Billing Area"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   157
         Top             =   240
         Width           =   6975
      End
   End
   Begin VB.Frame fraModify 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   3735
      Left            =   360
      TabIndex        =   131
      Top             =   480
      Width           =   11295
      Begin VB.ComboBox cmb_resl1 
         Height          =   315
         ItemData        =   "frmAMC.frx":00EC
         Left            =   2760
         List            =   "frmAMC.frx":00F6
         TabIndex        =   246
         Top             =   1560
         Width           =   855
      End
      Begin VB.ComboBox cmb_resp1 
         Height          =   315
         ItemData        =   "frmAMC.frx":0103
         Left            =   1080
         List            =   "frmAMC.frx":010D
         TabIndex        =   245
         Top             =   1560
         Width           =   855
      End
      Begin VB.ComboBox drp_chd1 
         Height          =   315
         ItemData        =   "frmAMC.frx":011A
         Left            =   1080
         List            =   "frmAMC.frx":0124
         Style           =   2  'Dropdown List
         TabIndex        =   239
         Top             =   2880
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.ComboBox cmb_sla1 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   4080
         Style           =   2  'Dropdown List
         TabIndex        =   227
         ToolTipText     =   "Select Mode Of Payment"
         Top             =   1560
         Width           =   2175
      End
      Begin VB.TextBox txt_enddt 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   9720
         MaxLength       =   30
         TabIndex        =   217
         Top             =   2160
         Width           =   1335
      End
      Begin VB.TextBox txt_oemhelpline1 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7920
         MaxLength       =   15
         TabIndex        =   205
         Top             =   2160
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txt_oemrefno1 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   4440
         MaxLength       =   30
         TabIndex        =   204
         Top             =   2160
         Width           =   1335
      End
      Begin VB.TextBox txt_oemvendor1 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   1080
         MaxLength       =   50
         TabIndex        =   203
         Top             =   2160
         Width           =   1335
      End
      Begin VB.ComboBox cbo_backln1 
         Height          =   315
         ItemData        =   "frmAMC.frx":0131
         Left            =   10200
         List            =   "frmAMC.frx":013B
         TabIndex        =   199
         Top             =   1560
         Width           =   855
      End
      Begin VB.OptionButton Option4 
         Caption         =   "ESD"
         Height          =   255
         Left            =   7440
         TabIndex        =   189
         Top             =   2520
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.OptionButton Option3 
         Caption         =   "GSD"
         Height          =   255
         Left            =   6480
         TabIndex        =   188
         Top             =   2520
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.ComboBox cboAmcType 
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   8760
         Style           =   2  'Dropdown List
         TabIndex        =   64
         Tag             =   "AMC Type"
         Top             =   1080
         Width           =   2295
      End
      Begin VB.TextBox txtNoEngineers 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7200
         MaxLength       =   50
         TabIndex        =   65
         Text            =   "1"
         Top             =   1560
         Width           =   1320
      End
      Begin VB.ComboBox cboProdDtlCat 
         Height          =   315
         Left            =   8900
         Style           =   2  'Dropdown List
         TabIndex        =   57
         Tag             =   "Product Category"
         Top             =   240
         Width           =   2055
      End
      Begin VB.TextBox txtPrdMdl 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   8900
         MaxLength       =   50
         TabIndex        =   60
         Tag             =   "Product Model"
         Top             =   705
         Width           =   1800
      End
      Begin VB.TextBox txtPrdTyp 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   58
         Tag             =   "Product Type"
         Top             =   705
         Width           =   2040
      End
      Begin VB.TextBox txtPrdMak 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5280
         MaxLength       =   50
         TabIndex        =   59
         Tag             =   "Make"
         Top             =   720
         Width           =   1920
      End
      Begin VB.TextBox txtCstDept 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5520
         MaxLength       =   50
         TabIndex        =   55
         Top             =   720
         Width           =   1680
      End
      Begin VB.TextBox txtSupArea 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   52
         Tag             =   "Supporting Location"
         Top             =   270
         Width           =   2040
      End
      Begin VB.TextBox txtCustAdd 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2760
         MaxLength       =   500
         TabIndex        =   56
         Tag             =   "Customer Address"
         Top             =   2880
         Visible         =   0   'False
         Width           =   8175
      End
      Begin VB.TextBox txtCstArea 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5295
         MaxLength       =   50
         TabIndex        =   54
         Tag             =   "Customer Area"
         Top             =   270
         Width           =   1800
      End
      Begin VB.TextBox txtmcno 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5280
         MaxLength       =   50
         TabIndex        =   62
         Top             =   1080
         Width           =   2160
      End
      Begin VB.TextBox txtConfig 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1560
         MaxLength       =   70
         MultiLine       =   -1  'True
         TabIndex        =   61
         Top             =   1050
         Width           =   2295
      End
      Begin VB.CommandButton cmdOkModify 
         Caption         =   "Ok"
         Height          =   255
         Left            =   8640
         Style           =   1  'Graphical
         TabIndex        =   66
         Top             =   3240
         Width           =   975
      End
      Begin VB.CommandButton cmdCancelModify 
         Appearance      =   0  'Flat
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   255
         Left            =   9840
         Style           =   1  'Graphical
         TabIndex        =   67
         Top             =   3240
         Width           =   975
      End
      Begin VB.TextBox txtBillingArea 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5280
         MaxLength       =   50
         TabIndex        =   53
         Tag             =   "Billing Location"
         Top             =   270
         Width           =   1680
      End
      Begin VB.TextBox txtAMCVal 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5280
         MaxLength       =   50
         TabIndex        =   63
         Tag             =   "AMC Value"
         Top             =   1080
         Width           =   2040
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "GSD            "
         Height          =   195
         Index           =   1
         Left            =   600
         TabIndex        =   238
         Top             =   2880
         Visible         =   0   'False
         Width           =   1110
      End
      Begin VB.Label lblModel2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Product Model"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7560
         TabIndex        =   237
         Top             =   720
         Width           =   1200
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "Config                                                        Machine No                                            AMC Type"
         Height          =   195
         Index           =   11
         Left            =   240
         TabIndex        =   216
         Top             =   1080
         Width           =   8400
      End
      Begin VB.Image imgHelpOEMvend1 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   2400
         Stretch         =   -1  'True
         Top             =   2160
         Width           =   255
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   $"frmAMC.frx":0148
         Height          =   195
         Index           =   7
         Left            =   240
         TabIndex        =   208
         Top             =   1560
         Width           =   9870
      End
      Begin VB.Label Label18 
         Caption         =   $"frmAMC.frx":01DD
         Height          =   255
         Index           =   1
         Left            =   0
         TabIndex        =   198
         Top             =   2160
         Width           =   11535
      End
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "AMC Value"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   9120
         TabIndex        =   154
         Top             =   1095
         Width           =   930
      End
      Begin VB.Label lblBillingArea 
         BackStyle       =   0  'Transparent
         Caption         =   "Billing Loc"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5760
         TabIndex        =   153
         Top             =   285
         Width           =   975
      End
      Begin VB.Image imgHelpBillingArea 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   6840
         Stretch         =   -1  'True
         Top             =   270
         Width           =   255
      End
      Begin VB.Image imgHelpDetProdMake 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   7200
         Stretch         =   -1  'True
         Top             =   720
         Width           =   255
      End
      Begin VB.Image imgHelpProdModel 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   10680
         Stretch         =   -1  'True
         Top             =   705
         Width           =   255
      End
      Begin VB.Image imgHelpDetProType 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   3600
         Stretch         =   -1  'True
         Top             =   705
         Width           =   255
      End
      Begin VB.Label lblCstDept 
         BackStyle       =   0  'Transparent
         Caption         =   "Customer Dept"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5520
         TabIndex        =   134
         Top             =   720
         Width           =   1335
      End
      Begin VB.Image imgHelpCstDept 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   5640
         Stretch         =   -1  'True
         Top             =   735
         Width           =   255
      End
      Begin VB.Image imgHelpCstArea 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   7080
         Stretch         =   -1  'True
         Top             =   270
         Width           =   255
      End
      Begin VB.Image imgHelpSupArea 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   3600
         Stretch         =   -1  'True
         Top             =   270
         Width           =   255
      End
      Begin VB.Label Label27 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cust. Address"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5400
         TabIndex        =   133
         Top             =   780
         Width           =   1200
      End
      Begin VB.Label lblCstArea 
         BackStyle       =   0  'Transparent
         Caption         =   "Supp Location                                               Cust Area                                          Prod Category"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   132
         Top             =   285
         Width           =   9015
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "Product Type                                             Product Make l"
         Height          =   195
         Index           =   6
         Left            =   240
         TabIndex        =   207
         Top             =   720
         Width           =   5085
      End
   End
   Begin VB.Frame fraAMCType 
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
      Height          =   7860
      Left            =   0
      TabIndex        =   106
      Top             =   120
      Visible         =   0   'False
      Width           =   12255
      Begin VB.CommandButton cmdOk 
         Caption         =   "Ok"
         Height          =   300
         Left            =   9240
         Style           =   1  'Graphical
         TabIndex        =   91
         Top             =   6660
         Width           =   1125
      End
      Begin VB.CommandButton cmdCancel 
         Appearance      =   0  'Flat
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   300
         Left            =   10440
         Style           =   1  'Graphical
         TabIndex        =   92
         Top             =   6660
         Width           =   1000
      End
      Begin TabDlg.SSTab SSTAmc 
         Height          =   6255
         Left            =   240
         TabIndex        =   109
         Top             =   480
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   11033
         _Version        =   393216
         Tabs            =   4
         Tab             =   1
         TabsPerRow      =   4
         TabHeight       =   520
         TabCaption(0)   =   "Contract Details"
         TabPicture(0)   =   "frmAMC.frx":0269
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "Label21"
         Tab(0).Control(1)=   "Label3"
         Tab(0).Control(2)=   "Label4"
         Tab(0).Control(3)=   "Label5"
         Tab(0).Control(4)=   "lblCustName"
         Tab(0).Control(5)=   "Shape2"
         Tab(0).Control(6)=   "lblDept"
         Tab(0).Control(7)=   "lblArea"
         Tab(0).Control(8)=   "Label1"
         Tab(0).Control(9)=   "Label8"
         Tab(0).Control(10)=   "Label26"
         Tab(0).Control(11)=   "imgHelpOrgLoc"
         Tab(0).Control(12)=   "lblOrgLoc"
         Tab(0).Control(13)=   "Label10"
         Tab(0).Control(14)=   "Label11"
         Tab(0).Control(15)=   "Label14(2)"
         Tab(0).Control(16)=   "Label18(5)"
         Tab(0).Control(17)=   "Label18(6)"
         Tab(0).Control(18)=   "lblReq(1)"
         Tab(0).Control(19)=   "dtpDummyexpdt"
         Tab(0).Control(20)=   "dtprecd"
         Tab(0).Control(21)=   "dtpretnd"
         Tab(0).Control(22)=   "imlClasp"
         Tab(0).Control(23)=   "dtpPODate"
         Tab(0).Control(24)=   "dtpAmcEndDate"
         Tab(0).Control(25)=   "dtpAmcStartDate"
         Tab(0).Control(26)=   "dtpAmcDate"
         Tab(0).Control(27)=   "txtSpecialCommitment"
         Tab(0).Control(28)=   "txtContractValue"
         Tab(0).Control(29)=   "txtAmcContractNumber"
         Tab(0).Control(30)=   "txtNoOfMonths"
         Tab(0).Control(31)=   "txtPOReference"
         Tab(0).Control(32)=   "txtCustomerName"
         Tab(0).Control(33)=   "lstCommon"
         Tab(0).Control(34)=   "txtDept"
         Tab(0).Control(35)=   "txtArea"
         Tab(0).Control(36)=   "cboSlaType"
         Tab(0).Control(37)=   "txtSlaRemarks"
         Tab(0).Control(38)=   "cboPmFrequency"
         Tab(0).Control(39)=   "txtSearch"
         Tab(0).Control(40)=   "txtPayMode"
         Tab(0).Control(41)=   "cboResponse"
         Tab(0).Control(42)=   "cboResolution"
         Tab(0).Control(43)=   "cboOLSR"
         Tab(0).Control(44)=   "txtBillValue"
         Tab(0).Control(45)=   "pctLocOuter"
         Tab(0).Control(46)=   "txtOrgLoc"
         Tab(0).Control(47)=   "optNew"
         Tab(0).Control(48)=   "optW2A"
         Tab(0).Control(49)=   "optA2A"
         Tab(0).Control(50)=   "txt_delivbls"
         Tab(0).Control(51)=   "Toolbar1"
         Tab(0).Control(52)=   "cbo_oe"
         Tab(0).Control(53)=   "cbo_Clari"
         Tab(0).Control(54)=   "txtbroe"
         Tab(0).Control(55)=   "txtesd"
         Tab(0).Control(56)=   "txtgsd"
         Tab(0).Control(57)=   "hocerem"
         Tab(0).Control(58)=   "txtadnlscope"
         Tab(0).Control(59)=   "chk_assign"
         Tab(0).Control(60)=   "cbo_Penalty"
         Tab(0).Control(61)=   "cbo_dum"
         Tab(0).Control(62)=   "txt_penalty"
         Tab(0).ControlCount=   63
         TabCaption(1)   =   "Machine Details"
         TabPicture(1)   =   "frmAMC.frx":0285
         Tab(1).ControlEnabled=   -1  'True
         Tab(1).Control(0)=   "Shape3"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).Control(1)=   "lblConNo"
         Tab(1).Control(1).Enabled=   0   'False
         Tab(1).Control(2)=   "lblConDate"
         Tab(1).Control(2).Enabled=   0   'False
         Tab(1).Control(3)=   "imgHelpConNo"
         Tab(1).Control(3).Enabled=   0   'False
         Tab(1).Control(4)=   "Label12"
         Tab(1).Control(4).Enabled=   0   'False
         Tab(1).Control(5)=   "cmdAll"
         Tab(1).Control(5).Enabled=   0   'False
         Tab(1).Control(6)=   "txtConNo"
         Tab(1).Control(6).Enabled=   0   'False
         Tab(1).Control(7)=   "cboDate"
         Tab(1).Control(7).Enabled=   0   'False
         Tab(1).Control(8)=   "cboType"
         Tab(1).Control(8).Enabled=   0   'False
         Tab(1).Control(9)=   "fraGrdDtl"
         Tab(1).Control(9).Enabled=   0   'False
         Tab(1).Control(10)=   "fraCtlDtl"
         Tab(1).Control(10).Enabled=   0   'False
         Tab(1).Control(11)=   "fraEntryDtl"
         Tab(1).Control(11).Enabled=   0   'False
         Tab(1).ControlCount=   12
         TabCaption(2)   =   "Bill Details"
         TabPicture(2)   =   "frmAMC.frx":02A1
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "pctOuter"
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "Spectrum Details"
         TabPicture(3)   =   "frmAMC.frx":02BD
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "msfSundtls"
         Tab(3).ControlCount=   1
         Begin VB.TextBox txt_penalty 
            Appearance      =   0  'Flat
            Height          =   525
            Left            =   -68040
            MaxLength       =   250
            MultiLine       =   -1  'True
            TabIndex        =   252
            Top             =   4080
            Width           =   4215
         End
         Begin VB.ComboBox cbo_dum 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   -72840
            Style           =   2  'Dropdown List
            TabIndex        =   244
            ToolTipText     =   "Select Mode Of Payment"
            Top             =   4920
            Width           =   1455
         End
         Begin VB.ComboBox cbo_Penalty 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   -69840
            Style           =   2  'Dropdown List
            TabIndex        =   243
            ToolTipText     =   "Select Mode Of Payment"
            Top             =   3840
            Width           =   1455
         End
         Begin VB.CheckBox chk_assign 
            Caption         =   "Assign Full OE To GSD"
            Height          =   255
            Left            =   -74640
            TabIndex        =   242
            Top             =   4560
            Width           =   2295
         End
         Begin VB.TextBox txtadnlscope 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   -73320
            MaxLength       =   1000
            TabIndex        =   233
            Top             =   5520
            Visible         =   0   'False
            Width           =   1575
         End
         Begin VB.TextBox hocerem 
            Height          =   855
            Left            =   -68040
            MaxLength       =   1000
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   224
            Top             =   5160
            Width           =   4575
         End
         Begin VB.TextBox txtgsd 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   -69720
            Locked          =   -1  'True
            MaxLength       =   25
            TabIndex        =   193
            Top             =   5520
            Visible         =   0   'False
            Width           =   1455
         End
         Begin VB.TextBox txtesd 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   -69720
            Locked          =   -1  'True
            MaxLength       =   25
            TabIndex        =   192
            Top             =   5760
            Visible         =   0   'False
            Width           =   1455
         End
         Begin VB.TextBox txtbroe 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   -70560
            MaxLength       =   50
            TabIndex        =   185
            ToolTipText     =   "Enter Special Commitments"
            Top             =   4245
            Width           =   2175
         End
         Begin VB.ComboBox cbo_Clari 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   -71640
            Style           =   2  'Dropdown List
            TabIndex        =   182
            ToolTipText     =   "Select Mode Of Payment"
            Top             =   5520
            Visible         =   0   'False
            Width           =   1455
         End
         Begin VB.ComboBox cbo_oe 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            ItemData        =   "frmAMC.frx":02D9
            Left            =   -73440
            List            =   "frmAMC.frx":02DB
            Style           =   2  'Dropdown List
            TabIndex        =   181
            ToolTipText     =   "Select Mode Of Payment"
            Top             =   3840
            Width           =   1455
         End
         Begin VB.PictureBox pctOuter 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   1740
            Left            =   -74520
            ScaleHeight     =   1710
            ScaleWidth      =   10755
            TabIndex        =   171
            Top             =   840
            Width           =   10785
            Begin VB.PictureBox pctInner 
               Appearance      =   0  'Flat
               BorderStyle     =   0  'None
               ForeColor       =   &H80000008&
               Height          =   270
               Left            =   -120
               ScaleHeight     =   270
               ScaleWidth      =   10455
               TabIndex        =   172
               Top             =   0
               Width           =   10455
               Begin VB.TextBox txtBillSNo 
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
                  Height          =   270
                  Index           =   0
                  Left            =   120
                  Locked          =   -1  'True
                  MaxLength       =   40
                  TabIndex        =   178
                  TabStop         =   0   'False
                  Top             =   0
                  Width           =   495
               End
               Begin VB.TextBox txtFrDate 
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
                  Height          =   270
                  Index           =   0
                  Left            =   2520
                  MaxLength       =   40
                  TabIndex        =   177
                  Tag             =   "Item Code"
                  Top             =   0
                  Width           =   1695
               End
               Begin VB.TextBox txtToDate 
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
                  Height          =   270
                  Index           =   0
                  Left            =   4200
                  Locked          =   -1  'True
                  MaxLength       =   40
                  TabIndex        =   176
                  Tag             =   "Description"
                  ToolTipText     =   "Maximum Length 40"
                  Top             =   0
                  Width           =   2055
               End
               Begin VB.TextBox txtAmount 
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
                  Height          =   270
                  Index           =   0
                  Left            =   6240
                  Locked          =   -1  'True
                  MaxLength       =   40
                  TabIndex        =   175
                  Tag             =   "Quantity"
                  Top             =   0
                  Width           =   1935
               End
               Begin VB.TextBox txtPayDate 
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
                  Height          =   270
                  Index           =   0
                  Left            =   8160
                  Locked          =   -1  'True
                  MaxLength       =   40
                  TabIndex        =   174
                  Tag             =   "Quantity"
                  Top             =   0
                  Width           =   1815
               End
               Begin VB.TextBox txtBillSupLoc 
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
                  Height          =   270
                  Index           =   0
                  Left            =   600
                  Locked          =   -1  'True
                  MaxLength       =   40
                  TabIndex        =   173
                  Tag             =   "Item Code"
                  Top             =   0
                  Width           =   1695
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
                  Height          =   270
                  Index           =   0
                  Left            =   10080
                  TabIndex        =   180
                  ToolTipText     =   "Click Here To Add An Item"
                  Top             =   0
                  Width           =   165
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
                  Height          =   270
                  Index           =   0
                  Left            =   10275
                  TabIndex        =   179
                  ToolTipText     =   "Click Here To Remove The Item"
                  Top             =   30
                  Width           =   135
               End
               Begin VB.Image imgHelpBillSupLoc 
                  Appearance      =   0  'Flat
                  BorderStyle     =   1  'Fixed Single
                  Height          =   270
                  Index           =   0
                  Left            =   2280
                  Stretch         =   -1  'True
                  Top             =   0
                  Width           =   255
               End
            End
         End
         Begin MSComctlLib.Toolbar Toolbar1 
            Height          =   870
            Left            =   -64920
            TabIndex        =   170
            ToolTipText     =   "Click on this button to goto Deliverables Window"
            Top             =   2760
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   1535
            ButtonWidth     =   1720
            ButtonHeight    =   1376
            Appearance      =   1
            ImageList       =   "imlClasp"
            _Version        =   393216
            BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
               NumButtons      =   1
               BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
                  Caption         =   "Deliverables"
                  ImageIndex      =   8
               EndProperty
            EndProperty
            BorderStyle     =   1
         End
         Begin VB.TextBox txt_delivbls 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   885
            Left            =   -68160
            MaxLength       =   250
            MultiLine       =   -1  'True
            TabIndex        =   169
            Top             =   2760
            Width           =   2895
         End
         Begin VB.OptionButton optA2A 
            BackColor       =   &H8000000A&
            Caption         =   "A 2 A"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   -64680
            TabIndex        =   166
            Top             =   720
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.OptionButton optW2A 
            BackColor       =   &H8000000A&
            Caption         =   "W 2 A"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   -66480
            TabIndex        =   165
            Top             =   720
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.OptionButton optNew 
            BackColor       =   &H8000000A&
            Caption         =   "New"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   -68160
            TabIndex        =   164
            Top             =   720
            Value           =   -1  'True
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.TextBox txtOrgLoc 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   -73440
            MaxLength       =   50
            TabIndex        =   12
            Tag             =   "Originating Location"
            Top             =   1500
            Width           =   2040
         End
         Begin VB.PictureBox pctLocOuter 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   630
            Left            =   -74640
            ScaleHeight     =   589.655
            ScaleMode       =   0  'User
            ScaleWidth      =   6075
            TabIndex        =   158
            Top             =   5880
            Visible         =   0   'False
            Width           =   6105
            Begin VB.PictureBox PctLocInner 
               Appearance      =   0  'Flat
               BorderStyle     =   0  'None
               ForeColor       =   &H80000008&
               Height          =   285
               Left            =   -120
               ScaleHeight     =   285
               ScaleWidth      =   5895
               TabIndex        =   160
               Top             =   0
               Width           =   5895
               Begin VB.TextBox txtBillLoc 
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
                  Left            =   3360
                  MaxLength       =   40
                  TabIndex        =   32
                  Top             =   0
                  Width           =   1815
               End
               Begin VB.TextBox txtAmt 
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
                  Left            =   2100
                  MaxLength       =   40
                  TabIndex        =   31
                  Top             =   0
                  Width           =   1280
               End
               Begin VB.TextBox txtLoc 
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
                  Left            =   410
                  MaxLength       =   40
                  TabIndex        =   30
                  Top             =   0
                  Width           =   1455
               End
               Begin VB.TextBox txtLocNo 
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
                  TabIndex        =   29
                  TabStop         =   0   'False
                  Top             =   0
                  Width           =   295
               End
               Begin VB.Label lblLocDelete 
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
                  Height          =   270
                  Index           =   0
                  Left            =   5715
                  TabIndex        =   162
                  ToolTipText     =   "Click Here To Remove The Item"
                  Top             =   30
                  Width           =   135
               End
               Begin VB.Label lblLocAdd 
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
                  Height          =   270
                  Index           =   0
                  Left            =   5520
                  TabIndex        =   161
                  ToolTipText     =   "Click Here To Add An Item"
                  Top             =   0
                  Width           =   165
                  WordWrap        =   -1  'True
               End
               Begin VB.Image imgHelpLoc 
                  Appearance      =   0  'Flat
                  BorderStyle     =   1  'Fixed Single
                  Height          =   285
                  Index           =   0
                  Left            =   1850
                  Stretch         =   -1  'True
                  Top             =   0
                  Width           =   255
               End
               Begin VB.Image imgHelpBillLoc 
                  Appearance      =   0  'Flat
                  BorderStyle     =   1  'Fixed Single
                  Height          =   285
                  Index           =   0
                  Left            =   5160
                  Stretch         =   -1  'True
                  Top             =   0
                  Width           =   255
               End
            End
            Begin VB.VScrollBar VScrollLoc 
               Height          =   270
               Left            =   5800
               TabIndex        =   159
               Top             =   0
               Width           =   255
            End
         End
         Begin VB.TextBox txtBillValue 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   -69840
            MaxLength       =   10
            TabIndex        =   19
            Tag             =   "Billing Amount"
            ToolTipText     =   "Enter Total Contract Value"
            Top             =   2400
            Width           =   1455
         End
         Begin VB.ComboBox cboOLSR 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Left            =   -73440
            Style           =   2  'Dropdown List
            TabIndex        =   18
            Tag             =   "Olsr Flag"
            Top             =   2400
            Width           =   2295
         End
         Begin VB.ComboBox cboResolution 
            Appearance      =   0  'Flat
            Height          =   315
            ItemData        =   "frmAMC.frx":02DD
            Left            =   -69840
            List            =   "frmAMC.frx":02DF
            Style           =   2  'Dropdown List
            TabIndex        =   26
            ToolTipText     =   "Select Mode Of Payment"
            Top             =   3420
            Width           =   1455
         End
         Begin VB.ComboBox cboResponse 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   -73440
            Style           =   2  'Dropdown List
            TabIndex        =   25
            ToolTipText     =   "Select Mode Of Payment"
            Top             =   3420
            Width           =   2295
         End
         Begin VB.TextBox txtPayMode 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   -73440
            MaxLength       =   25
            TabIndex        =   16
            Tag             =   "Payment Mode"
            ToolTipText     =   "Enter Purchase Order Reference Number"
            Top             =   2100
            Width           =   2055
         End
         Begin VB.TextBox txtSearch 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   -67320
            MaxLength       =   50
            TabIndex        =   7
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   1080
            Visible         =   0   'False
            Width           =   2640
         End
         Begin VB.ComboBox cboPmFrequency 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   -69840
            Style           =   2  'Dropdown List
            TabIndex        =   24
            ToolTipText     =   "Select Mode Of Payment"
            Top             =   3060
            Width           =   1455
         End
         Begin VB.Frame fraEntryDtl 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   2775
            Left            =   240
            TabIndex        =   129
            Top             =   3240
            Width           =   11055
            Begin VB.CommandButton cmdDel 
               Caption         =   "Delete "
               Height          =   375
               Left            =   120
               TabIndex        =   220
               Top             =   120
               Width           =   1095
            End
            Begin MSFlexGridLib.MSFlexGrid msfDelDtls 
               Height          =   975
               Left            =   120
               TabIndex        =   135
               Top             =   1680
               Visible         =   0   'False
               Width           =   1815
               _ExtentX        =   3201
               _ExtentY        =   1720
               _Version        =   393216
               Rows            =   1
               Cols            =   3
               FixedRows       =   0
               FixedCols       =   0
               ForeColor       =   0
               BackColorBkg    =   16777215
               GridColor       =   8421504
               AllowUserResizing=   1
               Appearance      =   0
               FormatString    =   "RecId  | Srno  | Con Type"
            End
            Begin MSFlexGridLib.MSFlexGrid msfEntryDtl 
               Height          =   2175
               Left            =   120
               TabIndex        =   130
               Top             =   480
               Width           =   10815
               _ExtentX        =   19076
               _ExtentY        =   3836
               _Version        =   393216
               Cols            =   12
               FixedCols       =   0
               ForeColor       =   0
               BackColorBkg    =   16777215
               GridColor       =   8421504
               GridLinesFixed  =   0
               AllowUserResizing=   1
               Appearance      =   0
            End
            Begin VB.Shape Shape9 
               BorderColor     =   &H00008000&
               BorderWidth     =   2
               Height          =   2625
               Left            =   15
               Top             =   120
               Width           =   10995
            End
         End
         Begin VB.TextBox txtSlaRemarks 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   -73680
            MaxLength       =   250
            MultiLine       =   -1  'True
            TabIndex        =   28
            Top             =   5280
            Visible         =   0   'False
            Width           =   5055
         End
         Begin VB.ComboBox cboSlaType 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   -73440
            Style           =   2  'Dropdown List
            TabIndex        =   23
            ToolTipText     =   "Select Mode Of Payment"
            Top             =   3060
            Width           =   2295
         End
         Begin VB.TextBox txtArea 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   -73440
            Locked          =   -1  'True
            TabIndex        =   10
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   1200
            Width           =   2280
         End
         Begin VB.TextBox txtDept 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   -68520
            Locked          =   -1  'True
            TabIndex        =   9
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   660
            Visible         =   0   'False
            Width           =   5040
         End
         Begin MSComctlLib.ListView lstCommon 
            Height          =   1095
            Left            =   -68280
            TabIndex        =   115
            Top             =   600
            Visible         =   0   'False
            Width           =   4575
            _ExtentX        =   8070
            _ExtentY        =   1931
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
               Object.Width           =   3352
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
         Begin VB.TextBox txtCustomerName 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   -73440
            Locked          =   -1  'True
            TabIndex        =   8
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   840
            Width           =   3720
         End
         Begin VB.TextBox txtPOReference 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   -73440
            MaxLength       =   25
            TabIndex        =   14
            ToolTipText     =   "Enter Purchase Order Reference Number"
            Top             =   1800
            Width           =   2535
         End
         Begin VB.TextBox txtNoOfMonths 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   -71535
            MaxLength       =   2
            TabIndex        =   21
            Tag             =   "No Of Months"
            Top             =   2760
            Width           =   375
         End
         Begin VB.TextBox txtAmcContractNumber 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   -69840
            Locked          =   -1  'True
            MaxLength       =   25
            TabIndex        =   11
            Top             =   1200
            Width           =   2055
         End
         Begin VB.TextBox txtContractValue 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   -69840
            MaxLength       =   10
            TabIndex        =   17
            Tag             =   "Contract Value"
            Top             =   2100
            Width           =   1455
         End
         Begin VB.TextBox txtSpecialCommitment 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   -73440
            MaxLength       =   50
            TabIndex        =   27
            ToolTipText     =   "Enter Special Commitments"
            Top             =   4245
            Width           =   2175
         End
         Begin MSComCtl2.DTPicker dtpAmcDate 
            Height          =   285
            Left            =   -69840
            TabIndex        =   13
            ToolTipText     =   "Select AMC Date"
            Top             =   1500
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   503
            _Version        =   393216
            Enabled         =   0   'False
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CustomFormat    =   "dd/MMM/yy"
            Format          =   74186755
            CurrentDate     =   36928
         End
         Begin MSComCtl2.DTPicker dtpAmcStartDate 
            Height          =   285
            Left            =   -73680
            TabIndex        =   20
            ToolTipText     =   "Select AMC Start Date"
            Top             =   2760
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   503
            _Version        =   393216
            Enabled         =   0   'False
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CustomFormat    =   "dd/MM/yyyy"
            Format          =   74186755
            CurrentDate     =   36930
         End
         Begin MSComCtl2.DTPicker dtpAmcEndDate 
            Height          =   285
            Left            =   -69840
            TabIndex        =   22
            ToolTipText     =   "Select AMC Start Date"
            Top             =   2760
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   503
            _Version        =   393216
            Enabled         =   0   'False
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CustomFormat    =   "dd/MM/yyyy"
            Format          =   74186755
            CurrentDate     =   36930
         End
         Begin VB.Frame fraCtlDtl 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   3015
            Left            =   0
            TabIndex        =   121
            Top             =   360
            Width           =   11415
            Begin VB.ComboBox cmb_resl 
               Height          =   315
               ItemData        =   "frmAMC.frx":02E1
               Left            =   2880
               List            =   "frmAMC.frx":02EB
               TabIndex        =   250
               Top             =   1440
               Width           =   735
            End
            Begin VB.ComboBox cmb_resp 
               Height          =   315
               ItemData        =   "frmAMC.frx":02F8
               Left            =   1080
               List            =   "frmAMC.frx":0302
               TabIndex        =   249
               Top             =   1440
               Width           =   735
            End
            Begin VB.ComboBox drp_chd 
               Height          =   315
               ItemData        =   "frmAMC.frx":030F
               Left            =   1080
               List            =   "frmAMC.frx":0319
               Style           =   2  'Dropdown List
               TabIndex        =   236
               Top             =   2400
               Visible         =   0   'False
               Width           =   1095
            End
            Begin VB.CheckBox chk_multiline 
               Caption         =   "Multiline"
               Height          =   255
               Left            =   7800
               TabIndex        =   232
               Top             =   1440
               Width           =   1215
            End
            Begin VB.ComboBox cmb_sla 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   4200
               Style           =   2  'Dropdown List
               TabIndex        =   48
               ToolTipText     =   "Select Mode Of Payment"
               Top             =   1440
               Width           =   2175
            End
            Begin VB.ComboBox cbo_backln 
               Height          =   315
               ItemData        =   "frmAMC.frx":0326
               Left            =   10080
               List            =   "frmAMC.frx":0330
               TabIndex        =   214
               Top             =   1440
               Width           =   855
            End
            Begin VB.TextBox txt_oemhelpline 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   9360
               MaxLength       =   50
               TabIndex        =   197
               Top             =   1920
               Visible         =   0   'False
               Width           =   1335
            End
            Begin VB.TextBox txt_oemrefno 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   4320
               MaxLength       =   50
               TabIndex        =   196
               Top             =   1920
               Visible         =   0   'False
               Width           =   1575
            End
            Begin VB.TextBox txt_oemvendor 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   285
               Left            =   1080
               MaxLength       =   50
               TabIndex        =   195
               Top             =   1920
               Visible         =   0   'False
               Width           =   1335
            End
            Begin VB.OptionButton Option2 
               Caption         =   "ESD"
               Height          =   255
               Left            =   9960
               TabIndex        =   187
               Top             =   2640
               Visible         =   0   'False
               Width           =   735
            End
            Begin VB.OptionButton Option1 
               Caption         =   "GSD"
               Height          =   255
               Left            =   9000
               TabIndex        =   186
               Top             =   2640
               Visible         =   0   'False
               Width           =   735
            End
            Begin VB.TextBox txtMacNo 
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
               Left            =   5040
               MaxLength       =   40
               TabIndex        =   45
               Top             =   1005
               Width           =   2175
            End
            Begin VB.TextBox txtNoEng 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   7200
               MaxLength       =   50
               TabIndex        =   50
               Text            =   "1"
               Top             =   1440
               Width           =   495
            End
            Begin VB.ComboBox cboAmc 
               Appearance      =   0  'Flat
               ForeColor       =   &H00000000&
               Height          =   315
               ItemData        =   "frmAMC.frx":033D
               Left            =   8760
               List            =   "frmAMC.frx":033F
               Style           =   2  'Dropdown List
               TabIndex        =   47
               Tag             =   "AMC Type"
               Top             =   960
               Width           =   2175
            End
            Begin VB.TextBox txtConfiguration 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1560
               MaxLength       =   70
               TabIndex        =   44
               Tag             =   "Configuration"
               Top             =   1005
               Width           =   2175
            End
            Begin VB.ComboBox cboProgCat 
               Height          =   315
               Left            =   8880
               Style           =   2  'Dropdown List
               TabIndex        =   40
               Tag             =   "ProduCt Category"
               Top             =   120
               Width           =   2055
            End
            Begin VB.TextBox txtPrdModel 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   8880
               TabIndex        =   43
               Tag             =   "Product Model"
               Top             =   555
               Width           =   1800
            End
            Begin VB.TextBox txtPrdMake 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   5040
               TabIndex        =   42
               Tag             =   "Make"
               Top             =   555
               Width           =   1920
            End
            Begin VB.TextBox txtPrdType 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1560
               MaxLength       =   50
               TabIndex        =   41
               Tag             =   "Product Type"
               Top             =   600
               Width           =   1920
            End
            Begin VB.TextBox txtCustDept 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1560
               MaxLength       =   50
               TabIndex        =   38
               Tag             =   "Customer Department"
               Top             =   615
               Width           =   1920
            End
            Begin VB.TextBox txtCustArea 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   5040
               MaxLength       =   50
               TabIndex        =   37
               Tag             =   "Customer Area"
               Top             =   120
               Width           =   1800
            End
            Begin VB.TextBox txtSupLoc 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1560
               MaxLength       =   50
               TabIndex        =   35
               Tag             =   "Supporting Location"
               Top             =   120
               Width           =   1920
            End
            Begin VB.TextBox txtAddress 
               Appearance      =   0  'Flat
               Height          =   210
               Left            =   5040
               MaxLength       =   200
               TabIndex        =   39
               Tag             =   "Customer Address"
               Top             =   615
               Width           =   1815
            End
            Begin VB.TextBox txtcustaddr 
               Appearance      =   0  'Flat
               ForeColor       =   &H00FF0000&
               Height          =   285
               Left            =   2760
               MaxLength       =   500
               TabIndex        =   49
               Tag             =   "Quantity"
               Top             =   2400
               Visible         =   0   'False
               Width           =   7455
            End
            Begin VB.CommandButton cmdsubmit 
               Caption         =   "Ok"
               Height          =   255
               Left            =   10320
               Style           =   1  'Graphical
               TabIndex        =   51
               Top             =   2400
               Width           =   975
            End
            Begin VB.TextBox txt_enddt1 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   7560
               MaxLength       =   50
               TabIndex        =   36
               Tag             =   "Billing  Location"
               Top             =   1920
               Visible         =   0   'False
               Width           =   1320
            End
            Begin VB.TextBox txtAmcValue 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   8880
               MaxLength       =   50
               TabIndex        =   46
               Tag             =   "AMC Value"
               Top             =   1005
               Visible         =   0   'False
               Width           =   2055
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "GSD                     Addrs"
               Height          =   195
               Index           =   0
               Left            =   600
               TabIndex        =   235
               Top             =   2520
               Visible         =   0   'False
               Width           =   2145
            End
            Begin VB.Label Label14 
               Caption         =   "Config                                                    Machine No                                            AMC Type"
               Height          =   255
               Index           =   4
               Left            =   240
               TabIndex        =   225
               Top             =   960
               Width           =   8535
            End
            Begin VB.Image imgHelpOEMvend 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   2400
               Stretch         =   -1  'True
               Top             =   1920
               Visible         =   0   'False
               Width           =   255
            End
            Begin VB.Label Label14 
               Caption         =   $"frmAMC.frx":0341
               Height          =   255
               Index           =   3
               Left            =   240
               TabIndex        =   202
               Top             =   1440
               Width           =   9975
            End
            Begin VB.Label Label14 
               Caption         =   "Product Category"
               Height          =   255
               Index           =   0
               Left            =   7320
               TabIndex        =   200
               Top             =   120
               Width           =   1935
            End
            Begin VB.Label Label18 
               Caption         =   " OEM/Vendor                          OEM/Vendor Ref No                                 B2B  Enddt"
               Height          =   255
               Index           =   0
               Left            =   0
               TabIndex        =   194
               Top             =   1920
               Visible         =   0   'False
               Width           =   7815
            End
            Begin VB.Label Label57 
               BackStyle       =   0  'Transparent
               Caption         =   "AMC Value"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   8760
               TabIndex        =   156
               Top             =   1080
               Visible         =   0   'False
               Width           =   975
            End
            Begin VB.Image imgHelpPrdModel 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   10665
               Stretch         =   -1  'True
               Top             =   555
               Width           =   255
            End
            Begin VB.Image imgHelpPrdMake 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   6945
               Stretch         =   -1  'True
               Top             =   555
               Width           =   255
            End
            Begin VB.Image imgHelpPrdType 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   3480
               Stretch         =   -1  'True
               Top             =   600
               Width           =   255
            End
            Begin VB.Label lblCustDept 
               BackStyle       =   0  'Transparent
               Caption         =   "Customer Dept"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   1680
               TabIndex        =   126
               Top             =   600
               Width           =   1455
            End
            Begin VB.Image imgHelpCustDept 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   3120
               Stretch         =   -1  'True
               Top             =   600
               Width           =   255
            End
            Begin VB.Image imgHelpCustArea 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   6840
               Stretch         =   -1  'True
               Top             =   120
               Width           =   255
            End
            Begin VB.Image imgHelpSupLOc 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   3480
               Stretch         =   -1  'True
               Top             =   120
               Width           =   255
            End
            Begin VB.Shape Shape7 
               BorderColor     =   &H00008000&
               BorderWidth     =   2
               Height          =   2865
               Left            =   0
               Top             =   120
               Width           =   11280
            End
            Begin VB.Label Label23 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Cust Address"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   5280
               TabIndex        =   125
               Top             =   600
               Width           =   1140
            End
            Begin VB.Label lblSupLoc 
               BackStyle       =   0  'Transparent
               Caption         =   "Supp Location"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   120
               TabIndex        =   124
               Top             =   210
               Width           =   1335
            End
            Begin VB.Label lblCustArea 
               BackStyle       =   0  'Transparent
               Caption         =   "Customer Area"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   3720
               TabIndex        =   123
               Top             =   120
               Width           =   1575
            End
            Begin VB.Label lblModel1 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Product Model"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   7320
               TabIndex        =   122
               Top             =   600
               Width           =   1200
            End
            Begin VB.Label lblBillLoc 
               BackStyle       =   0  'Transparent
               Caption         =   "Billing Loc."
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   5280
               TabIndex        =   155
               Top             =   240
               Width           =   1095
            End
            Begin VB.Label Label14 
               Caption         =   "Product Type                                            Product Make"
               Height          =   255
               Index           =   1
               Left            =   120
               TabIndex        =   201
               Top             =   600
               Width           =   4935
            End
         End
         Begin VB.Frame fraGrdDtl 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   2175
            Left            =   240
            TabIndex        =   127
            Top             =   1080
            Width           =   11055
            Begin MSFlexGridLib.MSFlexGrid msfDisplayDtl 
               Height          =   1815
               Left            =   120
               TabIndex        =   128
               Top             =   240
               Width           =   10815
               _ExtentX        =   19076
               _ExtentY        =   3201
               _Version        =   393216
               Cols            =   15
               FixedRows       =   0
               FixedCols       =   0
               ForeColor       =   4210816
               BackColorBkg    =   16777215
               AllowUserResizing=   1
               Appearance      =   0
            End
         End
         Begin MSFlexGridLib.MSFlexGrid msfSundtls 
            Height          =   4335
            Left            =   -74760
            TabIndex        =   136
            Top             =   1200
            Width           =   11055
            _ExtentX        =   19500
            _ExtentY        =   7646
            _Version        =   393216
            Cols            =   11
            FixedRows       =   0
            FixedCols       =   0
            ForeColor       =   0
            BackColorBkg    =   16777215
            GridColor       =   8421504
            AllowUserResizing=   1
            Appearance      =   0
         End
         Begin MSComCtl2.DTPicker dtpPODate 
            Height          =   285
            Left            =   -69840
            TabIndex        =   15
            ToolTipText     =   "Select AMC Date"
            Top             =   1800
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   503
            _Version        =   393216
            Enabled         =   0   'False
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CustomFormat    =   "dd/MMM/yy"
            Format          =   74186755
            CurrentDate     =   36928
         End
         Begin MSComctlLib.ImageList imlClasp 
            Left            =   -68040
            Top             =   5280
            _ExtentX        =   1005
            _ExtentY        =   1005
            BackColor       =   -2147483643
            ImageWidth      =   32
            ImageHeight     =   32
            MaskColor       =   12632256
            _Version        =   393216
            BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
               NumListImages   =   19
               BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frmAMC.frx":03D5
                  Key             =   ""
               EndProperty
               BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frmAMC.frx":07E4
                  Key             =   ""
               EndProperty
               BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frmAMC.frx":0C36
                  Key             =   ""
               EndProperty
               BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frmAMC.frx":0F50
                  Key             =   ""
               EndProperty
               BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frmAMC.frx":13A2
                  Key             =   ""
               EndProperty
               BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frmAMC.frx":16BC
                  Key             =   ""
               EndProperty
               BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frmAMC.frx":1F96
                  Key             =   ""
               EndProperty
               BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frmAMC.frx":2870
                  Key             =   ""
               EndProperty
               BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frmAMC.frx":2B8A
                  Key             =   ""
               EndProperty
               BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frmAMC.frx":3464
                  Key             =   ""
               EndProperty
               BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frmAMC.frx":3D3E
                  Key             =   ""
               EndProperty
               BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frmAMC.frx":4618
                  Key             =   ""
               EndProperty
               BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frmAMC.frx":4EF2
                  Key             =   ""
               EndProperty
               BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frmAMC.frx":57CC
                  Key             =   ""
               EndProperty
               BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frmAMC.frx":681E
                  Key             =   ""
               EndProperty
               BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frmAMC.frx":6B38
                  Key             =   ""
               EndProperty
               BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frmAMC.frx":6E52
                  Key             =   ""
               EndProperty
               BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frmAMC.frx":736C
                  Key             =   ""
               EndProperty
               BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
                  Picture         =   "frmAMC.frx":7C46
                  Key             =   ""
               EndProperty
            EndProperty
         End
         Begin VB.ComboBox cboType 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   360
            Style           =   2  'Dropdown List
            TabIndex        =   33
            Top             =   675
            Width           =   2175
         End
         Begin VB.ComboBox cboDate 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "dd-mmm-yy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   3
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   4560
            Style           =   2  'Dropdown List
            TabIndex        =   34
            Top             =   675
            Width           =   1575
         End
         Begin VB.TextBox txtConNo 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   7440
            MaxLength       =   50
            TabIndex        =   89
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   690
            Width           =   1320
         End
         Begin VB.CommandButton cmdAll 
            Caption         =   "Ok"
            Height          =   255
            Left            =   10200
            Style           =   1  'Graphical
            TabIndex        =   168
            Top             =   705
            Width           =   975
         End
         Begin MSComCtl2.DTPicker dtpretnd 
            Height          =   405
            Left            =   -65760
            TabIndex        =   221
            ToolTipText     =   "Select AMC Date"
            Top             =   2040
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   714
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CheckBox        =   -1  'True
            CustomFormat    =   "dd/MMM/yy"
            Format          =   74186755
            CurrentDate     =   36928
         End
         Begin MSComCtl2.DTPicker dtprecd 
            Height          =   405
            Left            =   -68280
            TabIndex        =   222
            ToolTipText     =   "Select AMC Date"
            Top             =   2040
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   714
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CheckBox        =   -1  'True
            CustomFormat    =   "dd/MMM/yy"
            Format          =   74186755
            CurrentDate     =   36928
         End
         Begin MSComCtl2.DTPicker dtpDummyexpdt 
            Height          =   405
            Left            =   -70440
            TabIndex        =   251
            ToolTipText     =   "Select AMC Start Date"
            Top             =   4920
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   714
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CheckBox        =   -1  'True
            CustomFormat    =   "dd/MM/yyyy"
            Format          =   74186755
            CurrentDate     =   36930
         End
         Begin VB.Label lblReq 
            Appearance      =   0  'Flat
            BackColor       =   &H80000004&
            Caption         =   "Sr#    Location                 Amount     Billing Location"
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
            Left            =   -74640
            TabIndex        =   234
            Top             =   5640
            Visible         =   0   'False
            Width           =   5265
            WordWrap        =   -1  'True
         End
         Begin VB.Label Label18 
            Caption         =   "Remarks                                            Br.OE"
            Height          =   255
            Index           =   6
            Left            =   -74520
            TabIndex        =   230
            Top             =   4320
            Width           =   10455
         End
         Begin VB.Label Label18 
            Caption         =   $"frmAMC.frx":8098
            Height          =   255
            Index           =   5
            Left            =   -68280
            TabIndex        =   229
            Top             =   4320
            Width           =   2055
         End
         Begin VB.Label Label14 
            Caption         =   "  Dummy Asst.                           Exp.Date                                        HOCE Remarks"
            Height          =   255
            Index           =   2
            Left            =   -74160
            TabIndex        =   226
            Top             =   4920
            Width           =   7455
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "OE Received at HOCE          OE Returned from HOCE   "
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   -68280
            TabIndex        =   223
            Top             =   1800
            Width           =   4740
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "OE Received                                              Penalty                                     Penalty Remarks"
            Height          =   195
            Left            =   -74760
            TabIndex        =   183
            Top             =   3840
            Width           =   8145
         End
         Begin VB.Label Label12 
            Caption         =   "Select All"
            Height          =   255
            Left            =   9240
            TabIndex        =   167
            Top             =   705
            Width           =   855
         End
         Begin VB.Label lblOrgLoc 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Orig Location                                          Contract Date"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   -74760
            TabIndex        =   163
            Top             =   1560
            Width           =   4845
         End
         Begin VB.Image imgHelpOrgLoc 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            Height          =   285
            Left            =   -71415
            Stretch         =   -1  'True
            Top             =   1500
            Width           =   255
         End
         Begin VB.Label Label26 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "OLSR                                                      Billing Value                               Deliverables "
            Height          =   195
            Left            =   -74760
            TabIndex        =   152
            Top             =   2445
            Width           =   7740
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Response                                               Resolution                             "
            Height          =   195
            Left            =   -74760
            TabIndex        =   151
            Top             =   3480
            Width           =   6270
         End
         Begin VB.Image imgHelpConNo 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   8760
            Stretch         =   -1  'True
            Top             =   690
            Width           =   255
         End
         Begin VB.Label lblConDate 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Installation Date"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2880
            TabIndex        =   120
            Top             =   735
            Width           =   1410
         End
         Begin VB.Label lblConNo 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "IC Number"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6240
            TabIndex        =   119
            Top             =   735
            Width           =   990
         End
         Begin VB.Shape Shape3 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   5625
            Left            =   120
            Top             =   480
            Width           =   11295
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "SLA Type                                               P.M. Frequency                             Deliverables"
            Height          =   195
            Left            =   -74760
            TabIndex        =   118
            Top             =   3120
            Width           =   6420
         End
         Begin VB.Label lblArea 
            AutoSize        =   -1  'True
            Caption         =   "Area Name                                             Contract No."
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   -74760
            TabIndex        =   117
            Top             =   1245
            Width           =   4740
         End
         Begin VB.Label lblDept 
            AutoSize        =   -1  'True
            Caption         =   "Dept. / Branch"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   -69840
            TabIndex        =   116
            Top             =   705
            Visible         =   0   'False
            Width           =   1260
         End
         Begin VB.Shape Shape2 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   5625
            Left            =   -75000
            Top             =   480
            Width           =   11415
         End
         Begin VB.Label lblCustName 
            AutoSize        =   -1  'True
            Caption         =   "Cust Name"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   -74760
            TabIndex        =   114
            Top             =   885
            Width           =   945
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "P.O. Reference                                           P.O. Date"
            Height          =   195
            Left            =   -74760
            TabIndex        =   113
            Top             =   1845
            Width           =   4695
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "AMC St Date                                            Expiry Date"
            Height          =   195
            Left            =   -74760
            TabIndex        =   112
            Top             =   2805
            Width           =   4740
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Months"
            Height          =   195
            Left            =   -72240
            TabIndex        =   111
            Top             =   2805
            Width           =   645
         End
         Begin VB.Label Label21 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Payment Mode                                        Contract Value"
            Height          =   195
            Left            =   -74760
            TabIndex        =   110
            Top             =   2145
            Width           =   4935
         End
      End
      Begin VB.Shape Shape1 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   7410
         Left            =   -480
         Top             =   120
         Width           =   11775
      End
      Begin VB.Label lblCustomer 
         AutoSize        =   -1  'True
         Caption         =   "Enquiry ID"
         Height          =   195
         Index           =   0
         Left            =   2880
         TabIndex        =   108
         Top             =   -3210
         Width           =   915
      End
      Begin VB.Label lblHeading 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000004&
         Caption         =   "AMC"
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
         Left            =   5385
         TabIndex        =   107
         Top             =   150
         Width           =   435
      End
   End
   Begin VB.Frame fraPanel 
      BorderStyle     =   0  'None
      Height          =   7935
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   11655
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
         Left            =   0
         TabIndex        =   94
         Top             =   360
         Width           =   11415
         Begin VB.TextBox txtCustomer 
            Appearance      =   0  'Flat
            Height          =   285
            Index           =   4
            Left            =   6240
            TabIndex        =   184
            Top             =   480
            Width           =   1935
         End
         Begin VB.TextBox txtCustomer 
            Appearance      =   0  'Flat
            Height          =   285
            Index           =   3
            Left            =   8310
            TabIndex        =   100
            Top             =   480
            Width           =   1935
         End
         Begin VB.CommandButton cmdGo 
            Caption         =   "Start"
            Height          =   285
            Index           =   0
            Left            =   10320
            Style           =   1  'Graphical
            TabIndex        =   99
            Top             =   150
            Width           =   1000
         End
         Begin VB.CommandButton cmdGo 
            Caption         =   "Reset"
            Height          =   285
            Index           =   1
            Left            =   10320
            Style           =   1  'Graphical
            TabIndex        =   98
            Top             =   480
            Width           =   1000
         End
         Begin VB.TextBox txtCustomer 
            Appearance      =   0  'Flat
            Height          =   285
            Index           =   2
            Left            =   4185
            TabIndex        =   97
            Top             =   480
            Width           =   1935
         End
         Begin VB.TextBox txtCustomer 
            Appearance      =   0  'Flat
            Height          =   285
            Index           =   1
            Left            =   2160
            TabIndex        =   96
            Top             =   480
            Width           =   1935
         End
         Begin VB.TextBox txtCustomer 
            Appearance      =   0  'Flat
            Height          =   285
            Index           =   0
            Left            =   120
            TabIndex        =   95
            Top             =   480
            Width           =   1935
         End
         Begin VB.Label lblCutomer 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Customer Area"
            Height          =   195
            Index           =   7
            Left            =   8310
            TabIndex        =   104
            Top             =   240
            Width           =   1305
         End
         Begin VB.Label lblCutomer 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Contract No                    Br.OE No"
            Height          =   195
            Index           =   6
            Left            =   4305
            TabIndex        =   103
            Top             =   240
            Width           =   3000
         End
         Begin VB.Label lblCutomer 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Contract Date"
            Height          =   195
            Index           =   5
            Left            =   2280
            TabIndex        =   102
            Top             =   240
            Width           =   1200
         End
         Begin VB.Label lblCutomer 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Customer Name"
            Height          =   195
            Index           =   4
            Left            =   120
            TabIndex        =   101
            Top             =   240
            Width           =   1395
         End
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
      Begin VB.CommandButton cmdAction 
         Caption         =   "Modify"
         Height          =   255
         Index           =   1
         Left            =   2193
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   1440
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Delete"
         Height          =   255
         Index           =   2
         Left            =   4266
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   1440
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Print"
         Enabled         =   0   'False
         Height          =   255
         Index           =   4
         Left            =   8412
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   1440
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Close"
         Height          =   255
         Index           =   5
         Left            =   10485
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   1440
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "View"
         Height          =   255
         Index           =   3
         Left            =   6339
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   1440
         Width           =   1000
      End
      Begin MSComctlLib.ListView lvwAmc 
         Height          =   5175
         Left            =   120
         TabIndex        =   90
         Top             =   1800
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   9128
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
         NumItems        =   7
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Text            =   "Sr.No"
            Object.Width           =   1235
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "Customer Name"
            Object.Width           =   4410
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "Customer Area"
            Object.Width           =   3175
         EndProperty
         BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   3
            Text            =   "Contract Date"
            Object.Width           =   3175
         EndProperty
         BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   4
            Text            =   "Contract No."
            Object.Width           =   2469
         EndProperty
         BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   5
            Text            =   "Payment Mode"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(7) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   6
            Text            =   "Contract Value"
            Object.Width           =   2646
         EndProperty
      End
      Begin VB.CommandButton cmdDesign 
         Enabled         =   0   'False
         Height          =   975
         Left            =   0
         TabIndex        =   105
         Top             =   360
         Width           =   11535
      End
      Begin VB.Label lblFormHeading 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "AMC"
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   0
         TabIndex        =   93
         Top             =   0
         Width           =   11475
      End
   End
End
Attribute VB_Name = "frmAMC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Program for AMC Form
'Programmer    :    Joseph John
'Date Created  :    06-Dec-2002
'Date Completed:    12-Dec-2002
'Modified Date :    18-Dec-2002
Option Explicit
Dim blnValidateFlag As Boolean
Dim strMode As String
Dim strArrCtrl() As String
Dim machineno() As String
'Dim intSrNo As Integer

'Private Sub cboContractNo_Click()
' If cboContractNo <> "" Then Call doLoadOldRecord
'End Sub
Private Function doLoadOldRecord()
Dim adrsRecord As New ADODB.Recordset
Dim adrsarea As New ADODB.Recordset
Dim adrsDept As New ADODB.Recordset
Dim strsql As String
Dim iLoop As Integer

If optW2A = True Then

   strsql = " Select b.D_WarrantyEndDate,b.n_recordid,b.N_ICConfigNo,c.t_flag ,c.t_vendorname," & _
        " c.t_machinemodelname,b.T_ConfigDetails,b.T_MachineNumber,b.T_OriginatingAName," & _
        " b.T_HostId,b.T_SupportingANAme ,b.T_Address,b.T_AreaCode," & _
        " b.T_DeptCode,'AMC' as T_Contracttype,c.t_mtype,b.T_conflag,b.T_machinemodel  From  Tbl_installation as a," & _
        " Tbl_installation_OldConfiguration as b,Tbl_machine_model as c Where  a.N_recordid = b.n_recordid  AND   " & _
        " b.T_MachineModel = c.n_recordid AND a.T_ICNo='" & txtConNo & "'"
              
   strsql = strsql & "  UNION  "
    
   strsql = strsql & " Select  b.D_WarrantyEndDate,b.n_recordid,b.N_ICConfigNo,'' as t_flag ,'' as t_vendorname," & _
        " '' as t_machinemodelname,b.T_ConfigDetails,b.T_MachineNumber,b.T_OriginatingAName," & _
        " b.T_HostId,b.T_SupportingANAme ,b.T_Address,b.T_AreaCode," & _
        " b.T_DeptCode,'AMC' as T_Contracttype,'' as t_mtype,b.T_conflag ,b.T_machinemodel From  Tbl_installation as a," & _
        " Tbl_installation_OldConfiguration as b Where  a.N_recordid = b.n_recordid  AND   " & _
        " (b.T_MachineModel = '' OR b.T_MachineModel Is Null) AND  a.T_ICNo='" & txtConNo & "'"
         
   Call doSqlSelect(strsql, adrsRecord)
   If adrsRecord.RecordCount > 0 Then
      adrsRecord.MoveFirst
      With msfDisplayDtl
           For iLoop = 1 To adrsRecord.RecordCount
               .Rows = .Rows + 1
               .TextMatrix(iLoop, 0) = ""
               If adrsRecord("D_WarrantyEndDate") <> "" Then .TextMatrix(iLoop, 1) = Format(adrsRecord("D_WarrantyEndDate"), glblDateFormat)
               If adrsRecord("n_recordid") <> "" Then .TextMatrix(iLoop, 2) = adrsRecord("n_recordid")
               If adrsRecord("N_ICConfigNo") <> "" Then .TextMatrix(iLoop, 3) = adrsRecord("N_ICConfigNo")
               If adrsRecord("t_flag") <> "" Then
                  If adrsRecord("t_flag") = "M" Then .TextMatrix(iLoop, 4) = "Machine"
                  If adrsRecord("t_flag") = "P" Then .TextMatrix(iLoop, 4) = "Peripheral"
                  If adrsRecord("t_flag") = "S" Then .TextMatrix(iLoop, 4) = "Software"
                  If adrsRecord("t_flag") = "N" Then .TextMatrix(iLoop, 4) = "Network"
               End If
               
               If adrsRecord("t_vendorname") <> "" Then .TextMatrix(iLoop, 5) = adrsRecord("t_vendorname")
               If adrsRecord("t_machinemodelname") <> "" Then .TextMatrix(iLoop, 6) = adrsRecord("t_machinemodelname")
               If adrsRecord("T_ConfigDetails") <> "" Then .TextMatrix(iLoop, 7) = adrsRecord("T_ConfigDetails")
               If adrsRecord("T_MachineNumber") <> "" Then .TextMatrix(iLoop, 8) = adrsRecord("T_MachineNumber")
               If adrsRecord("T_OriginatingAName") <> "" Then .TextMatrix(iLoop, 9) = adrsRecord("T_OriginatingAName")
               If adrsRecord("T_SupportingAName") <> "" Then .TextMatrix(iLoop, 10) = adrsRecord("T_SupportingAName")
               If adrsRecord("T_Address") <> "" Then .TextMatrix(iLoop, 11) = adrsRecord("T_Address")
               
'              If adrsRecord("T_AreaName") <> "" Then .TextMatrix(iLoop, 12) = adrsRecord("T_AreaName")
'              If adrsRecord("T_DeptName") <> "" Then .TextMatrix(iLoop, 13) = adrsRecord("T_DeptName")
                  
               If adrsRecord("T_AreaCode") <> "" Then
                  .TextMatrix(iLoop, 14) = adrsRecord("T_AreaCode")
                  strsql = "select  T_AreaName from tbl_custarea where T_AreaCode ='" & adrsRecord("T_AreaCode") & "' "
                  Call doSqlSelect(strsql, adrsarea)
                  If adrsarea.RecordCount > 0 Then .TextMatrix(iLoop, 12) = adrsarea("T_AreaName")
               End If
               
               If adrsRecord("T_DeptCode") <> "" Then
                  .TextMatrix(iLoop, 15) = adrsRecord("T_DeptCode")
                  strsql = "Select T_DeptName from tbl_custdept where T_DeptCode ='" & adrsRecord("T_DeptCode") & "'"
                  Call doSqlSelect(strsql, adrsDept)
                  If adrsDept.RecordCount > 0 Then .TextMatrix(iLoop, 13) = adrsDept("T_DeptName")
               End If
               
               If adrsRecord("T_Contracttype") <> "" Then .TextMatrix(iLoop, 16) = adrsRecord("T_Contracttype")
               If adrsRecord("t_mtype") <> "" Then .TextMatrix(iLoop, 17) = adrsRecord("t_mtype")
               If adrsRecord("T_conflag") <> "" Then .TextMatrix(iLoop, 18) = adrsRecord("T_conflag")
               If adrsRecord("T_HostId") <> "" Then .TextMatrix(iLoop, 19) = adrsRecord("T_HostId")
               
                    
               If adrsRecord("T_machinemodel") <> "" Then .TextMatrix(iLoop, 26) = adrsRecord("T_machinemodel")
                              
               .row = iLoop
               .Col = 0
'               Setselect*  .CellPicture = LoadPicture(App.Path & "\PIC\Help.bmp")
               Set .CellPicture = mdifrmCSMS.imlClaspAction.ListImages("HelpDtl").Picture
               adrsRecord.MoveNext
          Next iLoop
      End With
   End If
ElseIf optA2A = True Then
   strsql = " Select a.D_AMCExpiryDate,a.n_recordid,b.N_AmcConfigSNo,c.t_flag,c.t_vendorname," & _
        " c.t_machinemodelname,b.T_Configuration,b.T_Machinenumber,b.T_OriginatingAName," & _
        " b.T_HostId,b.T_SupportingAName ,b.T_CustAddr,b.T_AreaCode," & _
        " b.T_BillLocation,b.T_BillLocationCode,b.N_NoEngineer,b.T_SiteName,b.T_Skillset," & _
        " b.N_AMCValue,b.T_DeptCode,b.T_Contracttype,c.t_mtype,b.T_conflag,b.T_MachineModel  From " & _
        " Tbl_Amc_Header_ho as a, Tbl_Amc_Detail_Ho as b, " & _
        " Tbl_machine_model as c   Where   a.n_recordid = b.n_recordid  AND   " & _
        " b.T_MachineModel = c.n_recordid AND  a.T_AMCContractNumber='" & txtConNo & "'"
   strsql = strsql & "  UNION  "
    
   strsql = strsql & " Select a.D_AMCExpiryDate,a.n_recordid,b.N_AmcConfigSNo,'' as t_flag,'' as t_vendorname," & _
        " '' as t_machinemodelname,b.T_Configuration,b.T_Machinenumber,b.T_OriginatingAName," & _
        " b.T_HostId,b.T_SupportingAName ,b.T_CustAddr,b.T_AreaCode," & _
        " b.T_BillLocation,b.T_BillLocationCode,b.N_NoEngineer,b.T_SiteName,b.T_Skillset," & _
        " b.N_AMCValue, b.T_DeptCode,b.T_Contracttype,'' as t_mtype ,b.T_conflag,b.T_MachineModel" & _
        " From  Tbl_Amc_Header_ho as a, Tbl_Amc_Detail_Ho as b  Where  " & _
        " a.n_recordid = b.n_recordid  " & _
        " AND (b.T_MachineModel = '' OR b.T_MachineModel Is Null)  " & _
        " AND  a.T_AMCContractNumber='" & txtConNo & "'"
              
        'b.T_conflag ='N' AND
    
   Call doSqlSelect(strsql, adrsRecord)
   If adrsRecord.RecordCount > 0 Then
      adrsRecord.MoveFirst
      With msfDisplayDtl
           For iLoop = 1 To adrsRecord.RecordCount
               .Rows = .Rows + 1
               .TextMatrix(iLoop, 0) = ""
               If adrsRecord("D_AMCExpiryDate") <> "" Then .TextMatrix(iLoop, 1) = adrsRecord("D_AMCExpiryDate")
               If adrsRecord("n_recordid") <> "" Then .TextMatrix(iLoop, 2) = adrsRecord("n_recordid")
               If adrsRecord("N_AmcConfigSNo") <> "" Then .TextMatrix(iLoop, 3) = adrsRecord("N_AmcConfigSNo")
              
               If adrsRecord("t_flag") <> "" Then
                  If adrsRecord("t_flag") = "M" Then .TextMatrix(iLoop, 4) = "Machine"
                  If adrsRecord("t_flag") = "P" Then .TextMatrix(iLoop, 4) = "Peripheral"
                  If adrsRecord("t_flag") = "S" Then .TextMatrix(iLoop, 4) = "Software"
                  If adrsRecord("t_flag") = "N" Then .TextMatrix(iLoop, 4) = "Network"
               End If
               
               If adrsRecord("t_vendorname") <> "" Then .TextMatrix(iLoop, 5) = adrsRecord("t_vendorname")
               If adrsRecord("t_machinemodelname") <> "" Then .TextMatrix(iLoop, 6) = adrsRecord("t_machinemodelname")
               If adrsRecord("T_Configuration") <> "" Then .TextMatrix(iLoop, 7) = adrsRecord("T_Configuration")
               If adrsRecord("T_Machinenumber") <> "" Then .TextMatrix(iLoop, 8) = adrsRecord("T_Machinenumber")
               If adrsRecord("T_OriginatingAName") <> "" Then .TextMatrix(iLoop, 9) = adrsRecord("T_OriginatingAName")
               If adrsRecord("T_SupportingAName") <> "" Then .TextMatrix(iLoop, 10) = adrsRecord("T_SupportingAName")
               If adrsRecord("T_CustAddr") <> "" Then .TextMatrix(iLoop, 11) = adrsRecord("T_CustAddr")
               
'              If adrsRecord("T_AreaName") <> "" Then .TextMatrix(iLoop, 12) = adrsRecord("T_AreaName")
'              If adrsRecord("T_DeptName") <> "" Then .TextMatrix(iLoop, 13) = adrsRecord("T_DeptName")
               
               If adrsRecord("T_AreaCode") <> "" Then
                  .TextMatrix(iLoop, 14) = adrsRecord("T_AreaCode")
                  strsql = "select  T_AreaName from tbl_custarea where T_AreaCode ='" & adrsRecord("T_AreaCode") & "' "
                  Call doSqlSelect(strsql, adrsarea)
                  If adrsarea.RecordCount > 0 Then .TextMatrix(iLoop, 12) = adrsarea("T_AreaName")
               End If
               
               If adrsRecord("T_DeptCode") <> "" Then
                  .TextMatrix(iLoop, 15) = adrsRecord("T_DeptCode")
                  strsql = "Select T_DeptName from tbl_custdept where T_DeptCode ='" & adrsRecord("T_DeptCode") & "'"
                  Call doSqlSelect(strsql, adrsDept)
                  If adrsDept.RecordCount > 0 Then .TextMatrix(iLoop, 13) = adrsDept("T_DeptName")
               End If
                                
               If adrsRecord("T_Contracttype") <> "" Then .TextMatrix(iLoop, 16) = adrsRecord("T_Contracttype")
               If adrsRecord("t_mtype") <> "" Then .TextMatrix(iLoop, 17) = adrsRecord("t_mtype")
               If adrsRecord("T_conflag") <> "" Then .TextMatrix(iLoop, 18) = adrsRecord("T_conflag")
               If adrsRecord("T_HostId") <> "" Then .TextMatrix(iLoop, 19) = adrsRecord("T_HostId")
                               
               If adrsRecord("T_BillLocation") <> "" Then .TextMatrix(iLoop, 20) = adrsRecord("T_BillLocation")
               If adrsRecord("T_BillLocationCode") <> "" Then .TextMatrix(iLoop, 21) = adrsRecord("T_BillLocationCode")
               If adrsRecord("N_NoEngineer") <> "" Then .TextMatrix(iLoop, 22) = adrsRecord("N_NoEngineer")
               If adrsRecord("T_SiteName") <> "" Then .TextMatrix(iLoop, 23) = adrsRecord("T_SiteName")
               If adrsRecord("T_Skillset") <> "" Then .TextMatrix(iLoop, 24) = adrsRecord("T_Skillset")
               If adrsRecord("N_AMCValue") <> "" Then .TextMatrix(iLoop, 25) = adrsRecord("N_AMCValue")
                 
               If adrsRecord("T_machinemodel") <> "" Then .TextMatrix(iLoop, 26) = adrsRecord("T_machinemodel")
                 
               .row = iLoop
               .Col = 0
'               Set .CellPicture = LoadPicture(App.Path & "\PIC\Help.bmp")
                Set .CellPicture = mdifrmCSMS.imlClaspAction.ListImages("HelpDtl").Picture
               adrsRecord.MoveNext
          Next iLoop
      End With
   End If
End If

Set adrsRecord = Nothing
Set adrsarea = Nothing
Set adrsDept = Nothing
End Function

Private Sub cbo_backln_Change()
'If cbo_backln.ListIndex = 0 Then
'Label18(0).Visible = True
'txt_oemvendor.Visible = True
'txt_oemrefno.Visible = True
'txt_oemhelpline.Visible = True
'End If
End Sub

Private Sub cbo_backln_Click()
If cbo_backln.ListIndex = 0 Then
Label18(0).Visible = True
txt_oemvendor.Visible = True
txt_oemrefno.Visible = True
txt_oemhelpline.Visible = True
imgHelpOEMvend.Visible = True
txt_enddt1.Visible = True
txt_enddt1.Text = dtpAmcEndDate
ElseIf cbo_backln.ListIndex = 1 Then
Label18(0).Visible = False
txt_oemvendor.Visible = False
txt_oemrefno.Visible = False
txt_oemhelpline.Visible = False
imgHelpOEMvend.Visible = False
txt_enddt1.Visible = False
End If
End Sub

Private Sub cbo_backln1_Click()
If cbo_backln1.ListIndex = 0 Then
Label18(1).Visible = True
txt_oemvendor1.Visible = True
txt_oemrefno1.Visible = True
txt_oemhelpline1.Visible = True
imgHelpOEMvend1.Visible = True
txt_enddt.Visible = True
'txt_enddt = dtpAmcEndDate
ElseIf cbo_backln1.ListIndex = 1 Then
Label18(1).Visible = False
txt_oemvendor1.Visible = False
txt_oemrefno1.Visible = False
txt_oemhelpline1.Visible = False
imgHelpOEMvend1.Visible = False
txt_enddt.Visible = False
txt_oemvendor1 = ""
txt_oemrefno1 = ""
txt_oemhelpline1 = ""
txt_enddt = ""

End If
End Sub

Private Sub cbo_backln2_Click()
If cbo_backln2.ListIndex = 0 Then
Label18(2).Visible = True
txt_oemvendor2.Visible = True
txt_oemrefno2.Visible = True
txt_oemhelpline2.Visible = True
imgHelpOEMvend2.Visible = True
txt_enddt2.Visible = True
ElseIf cbo_backln2.ListIndex = 1 Then
Label18(2).Visible = False
txt_oemvendor2.Visible = False
txt_oemvendor2 = ""
txt_oemrefno2.Visible = False
txt_oemrefno2 = ""
txt_oemhelpline2.Visible = False
txt_oemhelpline2 = ""
imgHelpOEMvend2.Visible = False
txt_enddt2.Visible = False
txt_enddt2 = ""
End If

End Sub

Private Sub cbo_Clari_Click()
'If cbo_oe.Text = "Yes" And cbo_Clari.Text = "No" Then
'Toolbar1.Enabled = True
'SSTAmc.TabEnabled(1) = True
'Else
'Toolbar1.Enabled = False
'SSTAmc.TabEnabled(1) = False
'End If
End Sub

Private Sub cbo_dum_Change()
'If cbo_dum = "No" Then
'dtpDummyexpdt = Null
'End If
End Sub

Private Sub cbo_dum_Click()
If cbo_dum = "No" Then
dtpDummyexpdt = Null
End If
End Sub

Private Sub cbo_oe_Click()
'If cbo_oe.Text = "Yes" And cbo_Clari.Text = "No" Then
'Toolbar1.Enabled = True
'SSTAmc.TabEnabled(1) = True
'Else
'Toolbar1.Enabled = False
'SSTAmc.TabEnabled(1) = False
'End If
End Sub

Private Sub cboAmc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
    'Call doComboKdn(True, KeyCode)
    txtNoEng.SetFocus
    End If
End Sub

Private Sub cboAMCTyp_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboAmcType_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode <> 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboDate_Click()
    txtConNo = ""
    msfDisplayDtl.Rows = 1
End Sub

Private Sub cboDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboOLSR_Click()
    If cboOLSR.ListIndex = 1 Then
       txtBillValue = txtContractValue
    End If
End Sub

Private Sub cboOLSR_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboOLSR_LostFocus()
    If cboOLSR.ListIndex = 1 Then
       Call doDelLocCntrl
'       txtLoc(0) = udtsourceInfo.strSourceName
'       txtLoc(0).Tag = udtsourceInfo.strSourceID
'       txtBillLoc(0) = udtsourceInfo.strSourceName
'       txtBillLoc(0).Tag = udtsourceInfo.strSourceID
       txtLoc(0) = txtOrgLoc.Text
       txtLoc(0).Tag = lblOrgLoc.Tag
       txtBillLoc(0) = txtOrgLoc.Text
       txtBillLoc(0).Tag = lblOrgLoc.Tag
       txtAmt(0) = txtContractValue
    End If
End Sub

Private Sub cboPmFrequency_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then cboPmFrequency.ListIndex = -1
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub
''
''Private Sub cboProgCat_KeyDown(KeyCode As Integer, Shift As Integer)
''    If KeyCode = 46 Then cboProgCat.ListIndex = -1
''End Sub

Private Sub cboProdDtlCat_Click()
If cboProdDtlCat = "FMS" Then
Call do4fms
Else
Label14(11).Visible = True
txtConfig.Visible = True
txtmcno.Visible = True
'cboAmctype.Enabled = False
' txtPrdType = "FMS"
'txtPrdType.Tag = "F"
imgHelpDetProdMake.Enabled = True
imgHelpDetProType.Enabled = True
txtprdtyp.Enabled = True
txtPrdMak.Enabled = True
cboAmcType.Enabled = True

'cboAmcType.ListIndex = -1

    txtprdtyp = ""
    txtPrdMak = ""
    txtPrdMdl = ""
    txtConfig = ""
    lblModel2.Tag = ""
 End If
End Sub

Private Sub cboProdDtlCat_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
    If KeyCode = 46 Then cboProdDtlCat.ListIndex = -1
End Sub

Private Sub cboProgCat_Change()
'MsgBox "san"
End Sub

Private Sub cboProgCat_Click()
If cboProgCat = "FMS" Then
'Label6.Visible = False
txtConfiguration.Visible = False
txtMacNo.Visible = False
 txtPrdType = "FMS"
txtPrdType.Tag = "F"
txtConfiguration = "FMS"
imgHelpPrdType.Enabled = False
imgHelpPrdMake.Enabled = False
txtPrdType.Enabled = False
txtPrdMake.Enabled = False
txtPrdMake = "FMS"
txtPrdMake.Tag = "F"
If cboAmc.ListCount = 0 Then
    Call doUserListadd(cboAmc, "AMC", "ASC", "FMS", "ONE TIME", "ON CALL", "PS")
End If
cboAmc = "FMS"
cboAmc.Enabled = False
Else
'Label6.Visible = True
txtConfiguration.Visible = True
txtMacNo.Visible = True
cboAmc.Enabled = True
cboAmc.ListIndex = -1
' txtPrdType = "FMS"
'txtPrdType.Tag = "F"
imgHelpPrdType.Enabled = True
imgHelpPrdMake.Enabled = True
txtPrdType.Enabled = True
txtPrdMake.Enabled = True
cboAmc.Enabled = True
'txtPrdMake = "FMS"
'txtPrdMake.Tag = "F"
    txtPrdType = ""
    txtPrdMake = ""
    txtPrdModel = ""
    txtConfiguration = ""
    lblModel1.Tag = ""
End If
End Sub

Private Sub cboProgCat_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then cboProgCat.ListIndex = -1
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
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

Private Sub cboType_Click()
    If optW2A = True Or optA2A = True Then
       If cboType.ListIndex = 0 Then
          fraCtlDtl.Visible = False
          fraGrdDtl.Visible = True
          cboDate.Enabled = True
          txtConNo.Enabled = True
          cmdAll.Enabled = True
          
       ElseIf cboType.ListIndex = 1 Then
          fraCtlDtl.Visible = True
          fraGrdDtl.Visible = False
          cboDate.Enabled = False
          txtConNo.Enabled = False
          cmdAll.Enabled = False
       End If
       cboDate.ListIndex = -1
    End If
End Sub

Private Sub cboType_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doComboKdn(True, KeyCode)
End Sub

Private Sub cmd_delbles_Click()
frmdeliverables.Show
End Sub

Private Sub cmb_resl_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
cmb_sla.SetFocus
End If
End Sub

Private Sub cmb_resp_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
cmb_resl.SetFocus
End If
End Sub

Private Sub cmb_sla_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtNoEng.SetFocus
End If
End Sub

Private Sub cmdAction_Click(Index As Integer)
Dim strMsg As String
Call doClear(Me)
optNew.Value = True

lblCstDept.Tag = ""
lblCstArea.Tag = ""
'cboCustType.ListIndex = -1
cboPmFrequency.ListIndex = -1
cboResponse.ListIndex = -1
cboResolution.ListIndex = -1
txtLocNo(0) = 1
txtLocNo(0).Tag = 1
SSTAmc.Tab = 0
optNew.Enabled = True
optW2A.Enabled = True
optA2A.Enabled = True

Select Case Index
       Case 0
'            strMode = "INSERT"
'            fraAMCType.Visible = True
'            txtOrgLoc = udtsourceInfo.strSourceName
'            lblOrgLoc.Tag = udtsourceInfo.strSourceID
'            txtSupLoc = udtsourceInfo.strSourceName
'            Call doAssignServerDate
'            If txtSearch.Enabled = True Then txtSearch.SetFocus
'            cboOLSR.Enabled = False
       Case 1
            If lvwAmc.SelectedItem Is Nothing Then Exit Sub
            strMode = "MODIFY"
            If doValidateContract Then
               Call doLoadrecord
               fraAMCType.Visible = True
            End If
            optNew.Enabled = False
            optW2A.Enabled = False
            optA2A.Enabled = False
            cboOLSR.Enabled = False
       Case 2
            strMode = "DELETE"
            If lvwAmc.SelectedItem Is Nothing Then Exit Sub
            strMsg = MsgBox("Contract No :- " & lvwAmc.SelectedItem.SubItems(4) & vbCrLf & "Do You Want To Delete The Record", vbYesNo, "CSMS")
                
            If strMsg = vbYes Then Call doDeleterecord
            cboOLSR.Enabled = False
       Case 3
            If lvwAmc.SelectedItem Is Nothing Then Exit Sub
            strMode = "VIEW"
            Call doLoadrecord
            fraAMCType.Visible = True
            Call doLockme
            lvwAmc.Enabled = True
            optNew.Enabled = False
            optW2A.Enabled = False
            optA2A.Enabled = False
            msfEntryDtl.Enabled = True
            cboOLSR.Enabled = False
       Case 5
            Unload Me
            Exit Sub
       End Select
       
       lblHeading.Caption = strMode
End Sub

Private Function doDeleterecord()
Dim adrsPra As New ADODB.Recordset
Dim strNo As String
Dim strsql As String

    strNo = lvwAmc.SelectedItem.SubItems(4)
    
    strsql = "Select T_ContractNumber From  Pra_Billing  Where T_ContractNumber ='" & strNo & "' "
    Call doSqlSelect(strsql, adrsPra)
    
    If adrsPra.RecordCount > 0 Then
       Call doMsgDisplay("ASSL9999", "Invoice Generated For This Contract - Can't Be Deleted")
       Exit Function
    End If
    
    strsql = " Delete from Tbl_Amc_Detail_Ho Where n_recordid in (Select n_recordid from " & _
             " Tbl_Amc_Header_ho Where T_AMCContractNumber = '" & strNo & "' )"
    Call doSqlDelete(strsql)
    
    strsql = " Delete from Tbl_Amc_billing_ho Where n_recordid in (Select n_recordid from " & _
             " Tbl_Amc_Header_ho Where T_AMCContractNumber = '" & strNo & "' )"
    Call doSqlDelete(strsql)
    
    strsql = "Delete from Tbl_Amc_Header_ho where T_AMCContractNumber = '" & strNo & "' "
    Call doSqlDelete(strsql)
    
    Call doMsgDisplay("ASSL2026")
    Call doLoadData("SeverDate")
End Function

Private Function doAssignServerDate()
    dtpAmcDate.Value = glblServerDate
    dtpAmcStartDate = glblServerDate
   ' Call doSelDeliverables
    'lstvwdelivarables.Refresh
'    dtpOeDate = glblServerDate
End Function

Private Function doLockControl()
Dim ctlFrm As Control
Dim frmCtrlCnt As Integer
On Error Resume Next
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
On Error Resume Next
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

Private Function doValidateContract() As Boolean
Dim adrsVal As New ADODB.Recordset
Dim strsql As String
Dim fmschk As New ADODB.Recordset

    strsql = " Select * from Tbl_Amc_Detail_Ho as a,Tbl_Amc_Header_ho as b Where a.T_conflag='CON' " & _
             " AND a.n_recordid = b.n_recordid AND b.T_AMCContractNumber = '" & lvwAmc.SelectedItem.SubItems(4) & "'"
    Call doSqlSelect(strsql, adrsVal)
    If adrsVal.RecordCount > 0 Then
       Call doMsgDisplay("ASSL9999", "Cannot Modify - Some Record Are Converted")
       doValidateContract = False
       Exit Function
    End If
    
     strsql = "select t_res_cnt from tbl_budget where t_amccontractnumber ='" & lvwAmc.SelectedItem.SubItems(4) & "'"
    Call doSqlSelect(strsql, fmschk)
    If fmschk.RecordCount > 0 Then
    MsgBox "Resource count is " & fmschk!t_res_cnt
    End If

    
    
    doValidateContract = True
End Function

Private Function doLoadrecord()
Dim adrsHeader As New ADODB.Recordset
Dim adrsDtls As New ADODB.Recordset
Dim adrsBill As New ADODB.Recordset
Dim adrsLocBill As New ADODB.Recordset
Dim adrsDept As New ADODB.Recordset
Dim adrsSun As New ADODB.Recordset
Dim strConNo As String
Dim strsql As String
Dim iLoop As Integer
Dim adrsdeliver As New ADODB.Recordset
Dim deliverbls As String

'Dim iLoop As Integer
'Dim adrsdeliver As New ADODB.Recordset
'Dim i  As Integer
' strConNo = lvwAmc.SelectedItem.SubItems(4)
'     strsql = " select * From tbl_deliverupd Where t_contractno ='" & strConNo & "'"
'       Call doSqlSelect(strsql, adrsdeliver)
'       If adrsdeliver.RecordCount > 0 Then
'             lstvwdelivarables.Refresh
'        adrsdeliver.MoveFirst
'       End If
'       For i = 1 To lstvwdelivarables.ListItems.count
'       lstvwdelivarables.ListItems(i).Checked = False
'       Next i
'       Do While Not adrsdeliver.EOF
'
'        For i = 1 To lstvwdelivarables.ListItems.count
'        'MsgBox adrsdeliver!Deliver_code
'        'lstvwdelivarables.ListItems(i).Checked = False
'        If lstvwdelivarables.ListItems(i).SubItems(1) = adrsdeliver!Deliver_code Then
'         lstvwdelivarables.ListItems(i).Checked = True
'         'lstvwdelivarables.ListItems(i).SubItems(1)
'          'strsql = "insert into tbl_deliverupd(t_contractno,Deliver_code) values('" & txtAmcContractNumber & "','" & lstvwdelivarables.ListItems(i).SubItems(1) & "')"
'          'Call doSqlInsert(strsql)
'        End If
'       Next
'       adrsdeliver.MoveNext
'       Loop
'






    strConNo = lvwAmc.SelectedItem.SubItems(4)
    'Loading The Header
    strsql = " Select a.t_penalty_remarks,a.d_dummy_asst_dt,a.t_dummy_asst,a.t_Penalty,a.chdfull,a.t_adnlscope,a.t_hocerem,a.d_oerecd,a.d_oeretnd,a.esdvalue,a.gsdvalue,a.t_Brno,a.t_clari,a.t_oe,a.n_recordid,a.T_AMCContractNumber,a.D_AMCContractDate,a.T_CustCode," & _
        " a.T_AreaCode,a.T_DeptCode,a.T_POReference,a.D_PODate,a.D_AMCStartDate," & _
        " a.D_AMCExpiryDate,a.N_AMCContractValue,a.N_AMCPeriod,(a.N_BillType + ' - ' + e.T_BillDesc) as billtype, " & _
        " a.T_SLAType,a.T_PMFrequency,a.T_Remarks,a.T_SLARemarks,a.T_response,a.T_resolution," & _
        " a.T_Conversiontype,a.T_OlsrFlag,a.N_BillAmount,a.T_OriginatingAName,a.T_OriginatingAreaCode," & _
        " a.T_CustName,a.T_AreaName,a.T_DeptName FROM Tbl_Amc_Header_ho as a," & _
        " Tbl_billing_type as e WHERE " & _
        " a.N_BillType=e.T_BillType and a.t_conflag not in ('CAN','DEL','OCN') AND a.T_AMCContractNumber = '" & strConNo & "'"
        
    
    Call doSqlSelect(strsql, adrsHeader)
    
    'Loading The Detail
    strsql = " Select a.t_conflag,a.d_rptdate,a.d_amcexpirydate as edt,a.d_amcstartdate as sdt,a.chdflg,a.t_resp,a.t_resl,a.t_slatype,a.d_enddate,a.f_backline,a.t_oem_vendor,a.t_oem_refno,a.t_oem_helpline,a.divi,a.N_AmcConfigSNo,a.n_recordid,a.N_Conversionrecordid,a.N_ConfigSno," & _
        " a.T_Conversiontype,a.T_Contracttype,a.T_Olsr,a.T_MachineModel,a.T_Machinenumber, " & _
        " a.T_Configuration,a.T_OriginatingAName,a.T_SupportingAName,a.T_SupportingAreaCode,a.T_CustAddr, " & _
        " a.T_AreaCode,a.T_DeptCode,a.T_RenewalFlag,a.T_OlsrFlag,a.T_conflag,a.D_Condate," & _
        " a.N_NoEngineer,a.T_SiteName,a.N_AMCValue,a.T_BillLocation,a.T_BillLocationCode," & _
        " a.T_Skillset,d.t_mtype,d.t_vendorname,d.t_flag ,d.T_MachineModelname, a.T_HostId  FROM   " & _
        " Tbl_Amc_Detail_Ho as a,Tbl_machine_model as d," & _
        " Tbl_Amc_Header_ho as e  Where  e.T_AMCContractNumber = '" & strConNo & "'  AND " & _
        " a.n_recordid = e.n_recordid AND e.t_conflag not in ('CAN','DEL','OCN') and  a.T_MachineModel = d.n_recordid  " & _
        " "
    strsql = strsql & " UNION  "
    strsql = strsql & " Select  a.t_conflag,a.d_rptdate,a.d_amcexpirydate as edt,a.d_amcstartdate as sdt,a.chdflg,a.t_resp,a.t_resl,a.t_slatype,a.d_enddate,a.f_backline,a.t_oem_vendor,a.t_oem_refno,a.t_oem_helpline,a.divi,a.N_AmcConfigSNo,a.n_recordid,a.N_Conversionrecordid,a.N_ConfigSno," & _
        " a.T_Conversiontype,a.T_Contracttype,a.T_Olsr,a.T_MachineModel,a.T_Machinenumber, " & _
        " a.T_Configuration,a.T_OriginatingAName,a.T_SupportingAName,a.T_SupportingAreaCode,a.T_CustAddr, " & _
        " a.T_AreaCode,a.T_DeptCode,a.T_RenewalFlag,a.T_OlsrFlag,a.T_conflag,a.D_Condate," & _
        " a.N_NoEngineer,a.T_SiteName,a.N_AMCValue,a.T_BillLocation,a.T_BillLocationCode," & _
        " a.T_Skillset,'' as t_mtype,'' as t_vendorname,'' as t_flag,'' as T_MachineModelname, a.T_HostId    FROM   " & _
        " Tbl_Amc_Detail_Ho as a,Tbl_Amc_Header_ho as e " & _
        " Where  e.T_AMCContractNumber = '" & strConNo & "' AND e.t_conflag not in ('CAN','DEL','OCN') and a.n_recordid = e.n_recordid " & _
        " AND (a.T_MachineModel = '' OR  a.T_MachineModel Is Null)  " & _
        " ORDER BY  a.N_AmcConfigSNo  "


    Call doSqlSelect(strsql, adrsDtls)
    
    'Loading Billing Details
    strsql = " Select a.T_BillLocName,a.T_BillLoccode,a.N_BillingNo,a.n_recordid,a.D_From,a.D_To,a.N_Amount,a.D_DueDate FROM " & _
        " Tbl_Amc_billing_ho as a ,Tbl_Amc_Header_ho as b Where  b.T_AMCContractNumber = '" & strConNo & "' " & _
        " AND a.n_recordid = b.n_recordid ORDER BY  a.N_BillingNo  "

    Call doSqlSelect(strsql, adrsBill)
    
    strsql = " Select a.N_AmcConfigSNo,a.n_recordid,a.T_ServiceType,a.D_AMCStartDate," & _
             " a.D_AMCExpiryDate,a.N_AMCPeriod,d.T_MachineModelname,b.T_Machinenumber, " & _
             " b.T_HostId  FROM tbl_Amc_Sun as a,Tbl_Amc_Detail_Ho as b, " & _
             " Tbl_Amc_Header_ho as c,Tbl_machine_model as d   Where  c.T_AMCContractNumber ='" & strConNo & "'  AND " & _
             " c.n_recordid = b.n_recordid AND  a.n_recordid = b.n_recordid AND  " & _
             " a.N_AmcConfigSNo = b.N_AmcConfigSNo And b.T_MachineModel = d.n_recordid ORDER BY  a.N_AmcConfigSNo "
    
    Call doSqlSelect(strsql, adrsSun)
    
    If adrsHeader.RecordCount > 0 Then
       adrsHeader.MoveFirst
       If adrsHeader("n_recordid") <> "" Then txtAmcContractNumber.Tag = adrsHeader("n_recordid")
       txtAmcContractNumber = strConNo
        If adrsHeader("t_clari") <> "" Then cbo_Clari = adrsHeader("t_clari")
        If adrsHeader("t_oe") <> "" Then cbo_oe = adrsHeader("t_oe")

       If adrsHeader("D_AMCContractDate") <> "" Then dtpAmcDate = adrsHeader("D_AMCContractDate")
       If adrsHeader("T_CustCode") <> "" Then lblCustName.Tag = adrsHeader("T_CustCode")
       If adrsHeader("T_CustName") <> "" Then txtCustomerName = adrsHeader("T_CustName")
       If adrsHeader("T_AreaCode") <> "" Then lblArea.Tag = adrsHeader("T_AreaCode")
       If adrsHeader("T_AreaName") <> "" Then txtArea = adrsHeader("T_AreaName")
       If adrsHeader("T_DeptCode") <> "" Then lblDept.Tag = adrsHeader("T_DeptCode")
       If adrsHeader("T_DeptName") <> "" Then txtDept = adrsHeader("T_DeptName")
       If adrsHeader("T_POReference") <> "" Then txtPOReference = adrsHeader("T_POReference")
       If adrsHeader("D_AMCStartDate") <> "" Then dtpAmcStartDate = adrsHeader("D_AMCStartDate")
       If adrsHeader("D_AMCExpiryDate") <> "" Then dtpAmcEndDate = adrsHeader("D_AMCExpiryDate")
       If adrsHeader("N_AMCContractValue") <> "" Then txtContractValue = adrsHeader("N_AMCContractValue")
        If adrsHeader("N_AMCContractValue") <> "" Then txtBillValue = adrsHeader("N_AMCContractValue")
       If adrsHeader("N_AMCPeriod") <> "" Then txtNoOfMonths = adrsHeader("N_AMCPeriod")
       If adrsHeader("BillType") <> "" Then txtPayMode = adrsHeader("BillType")
              If Trim(adrsHeader("t_Penalty")) <> "" Then cbo_Penalty = Trim(adrsHeader("t_Penalty"))
         If Trim(adrsHeader("t_penalty_remarks")) <> "" Then txt_penalty = Trim(adrsHeader("t_penalty_remarks"))
       If adrsHeader("T_SLAType") <> "" Then
          If adrsHeader("T_SLAType") = "N" Then cboSlaType.ListIndex = 0
          If adrsHeader("T_SLAType") = "S" Then cboSlaType.ListIndex = 1
          If adrsHeader("T_SLAType") = "N" Then cmb_sla.ListIndex = 0
          If adrsHeader("T_SLAType") = "S" Then cmb_sla.ListIndex = 1
       End If
      If adrsHeader("esdvalue") <> "" Then txtesd = adrsHeader("esdvalue")
      If adrsHeader("gsdvalue") <> "" Then txtgsd = adrsHeader("gsdvalue")
       If adrsHeader("T_OlsrFlag") <> "" Then
          If adrsHeader("T_OlsrFlag") = "Y" Then cboOLSR.ListIndex = 0
          If adrsHeader("T_OlsrFlag") = "N" Then cboOLSR.ListIndex = 1
       End If
       If adrsHeader("N_BillAmount") <> "" Then txtBillValue = adrsHeader("N_BillAmount")
       
'       If adrsHeader("T_Servicetype") <> "" Then cboCustType = adrsHeader("T_Servicetype")
       If adrsHeader("T_PMFrequency") <> "" Then cboPmFrequency = adrsHeader("T_PMFrequency")
       If adrsHeader("T_Remarks") <> "" Then txtSpecialCommitment = adrsHeader("T_Remarks")
       If adrsHeader("T_SLARemarks") <> "" Then txtSlaRemarks = adrsHeader("T_SLARemarks")
       If adrsHeader("D_PODate") <> "" Then dtpPODate = adrsHeader("D_PODate")
        If adrsHeader("t_brno") <> "" Then txtbroe = adrsHeader("t_brno")
          'a.d_enddate,a.f_backline a.d_oerecd,a.d_oeretnd
             If adrsHeader("d_dummy_asst_dt") <> "" Then dtpDummyexpdt = adrsHeader("d_dummy_asst_dt")
          If adrsHeader("d_oerecd") <> "" Then dtprecd = adrsHeader("d_oerecd")
          If adrsHeader("d_oeretnd") <> "" Then dtpretnd = adrsHeader("d_oeretnd")
          If adrsHeader("t_hocerem") <> "" Then hocerem = adrsHeader("t_hocerem")
         If adrsHeader("t_adnlscope") <> "" Then txtadnlscope = adrsHeader("t_adnlscope")
       If adrsHeader("T_response") <> "" Then cboResponse = adrsHeader("T_response") Else cboResponse.ListIndex = -1
       If adrsHeader("T_resolution") <> "" Then cboResolution = adrsHeader("T_resolution") Else cboResolution.ListIndex = -1
'       If adrsHeader("T_response") <> "" Then cmb_resp = adrsHeader("T_response") Else cmb_resp = ""
'       If adrsHeader("T_resolution") <> "" Then cmb_resl = adrsHeader("T_resolution") Else cmb_resl = ""
       If Trim(adrsHeader("t_dummy_asst")) <> "" Then cbo_dum = Trim(adrsHeader("t_dummy_asst")) Else cbo_dum.ListIndex = 1
       If adrsHeader("T_OriginatingAName") <> "" Then txtOrgLoc = adrsHeader("T_OriginatingAName")
       If adrsHeader("T_OriginatingAreaCode") <> "" Then lblOrgLoc.Tag = adrsHeader("T_OriginatingAreaCode")
       
       If adrsHeader("T_Conversiontype") <> "" Then
          If adrsHeader("T_Conversiontype") = "New" Then optNew.Value = True
          If adrsHeader("T_Conversiontype") = "W2S" Then optW2A.Value = True
          If adrsHeader("T_Conversiontype") = "S2S" Then optA2A.Value = True
       End If
       Option1.Enabled = True
       Option3.Enabled = True
       Option5.Enabled = True
       Option2.Enabled = True
       Option4.Enabled = True
       Option6.Enabled = True
       If adrsHeader("esdvalue") > 0 And Val(adrsHeader("gsdvalue")) = 0 Then
       Option1.Enabled = False
       Option2.Value = True
       Option3.Enabled = False
       Option5.Enabled = False
       ElseIf adrsHeader("gsdvalue") > 0 And Val(adrsHeader("esdvalue")) = 0 Then
       Option2.Enabled = False
       Option1.Value = True
       Option4.Enabled = False
       Option6.Enabled = False
       End If
       
       If adrsHeader("chdfull") <> "" Then chk_assign.Value = 1 Else chk_assign.Value = 0
       
    End If
    
    If adrsDtls.RecordCount > 0 Then
       adrsDtls.MoveFirst
        For iLoop = 1 To adrsDtls.RecordCount
            With msfEntryDtl
                 .Rows = msfEntryDtl.Rows + 1
                 If adrsDtls("N_AmcConfigSNo") <> "" Then .TextMatrix(iLoop, 0) = adrsDtls("N_AmcConfigSNo")
                 If adrsDtls("N_Conversionrecordid") <> "" Then .TextMatrix(iLoop, 1) = adrsDtls("N_Conversionrecordid")
                 .TextMatrix(iLoop, 2) = ""
                 
                 If adrsDtls("T_Conversiontype") <> "" Then .TextMatrix(iLoop, 3) = adrsDtls("T_Conversiontype")
                 If adrsDtls("T_Contracttype") <> "" Then .TextMatrix(iLoop, 4) = adrsDtls("T_Contracttype")
                 
                 If adrsDtls("t_mtype") <> "" Then .TextMatrix(iLoop, 5) = adrsDtls("t_mtype")
                 If adrsDtls("t_vendorname") <> "" Then .TextMatrix(iLoop, 6) = adrsDtls("t_vendorname")
                 If adrsDtls("T_MachineModelname") <> "" Then .TextMatrix(iLoop, 7) = adrsDtls("T_MachineModelname")
                 If adrsDtls("T_Configuration") <> "" Then .TextMatrix(iLoop, 8) = adrsDtls("T_Configuration")
                 If adrsDtls("T_Machinenumber") <> "" Then .TextMatrix(iLoop, 9) = adrsDtls("T_Machinenumber")
                 
                 If adrsDtls("T_SupportingAreaCode") <> "" Then .TextMatrix(iLoop, 10) = adrsDtls("T_SupportingAreaCode")
                 If adrsDtls("T_SupportingAName") <> "" Then .TextMatrix(iLoop, 12) = adrsDtls("T_SupportingAName")
                 If adrsDtls("T_CustAddr") <> "" Then .TextMatrix(iLoop, 13) = adrsDtls("T_CustAddr")
                 If adrsDtls("T_RenewalFlag") <> "" Then .TextMatrix(iLoop, 14) = adrsDtls("T_RenewalFlag")
''                 If adrsDtls("T_AreaName") <> "" Then .TextMatrix(iLoop, 14) = adrsDtls("T_AreaName")
                 
                 If adrsDtls("t_flag") <> "" Then
                   If adrsDtls("t_flag") = "M" Then .TextMatrix(iLoop, 17) = "Machine"
                   If adrsDtls("t_flag") = "P" Then .TextMatrix(iLoop, 17) = "Peripheral"
                   If adrsDtls("t_flag") = "S" Then .TextMatrix(iLoop, 17) = "Software"
                   If adrsDtls("t_flag") = "N" Then .TextMatrix(iLoop, 17) = "Network"
                   If adrsDtls("t_flag") = "F" Then .TextMatrix(iLoop, 17) = "FMS"
      
                   '.TextMatrix(iLoop, 16) = cboProgCat
                 End If

                 If adrsDtls("T_AreaCode") <> "" Then
                    .TextMatrix(iLoop, 18) = adrsDtls("T_AreaCode")
                    strsql = " Select T_AreaName from tbl_CustArea  where T_AreaCode  ='" & adrsDtls("T_AreaCode") & "'"
                    Call doSqlSelect(strsql, adrsDept)
                    If adrsDept.RecordCount > 0 Then
                       If adrsDept("T_AreaName") <> "" Then .TextMatrix(iLoop, 15) = adrsDept("T_AreaName")
                    End If
                 End If
                    
                 If adrsDtls("T_DeptCode") <> "" Then
                    .TextMatrix(iLoop, 19) = adrsDtls("T_DeptCode")
                    strsql = " Select T_DeptName from tbl_CustDept  where T_DeptCode  ='" & adrsDtls("T_DeptCode") & "'"
                    Call doSqlSelect(strsql, adrsDept)
                    If adrsDept.RecordCount > 0 Then
                       If adrsDept("T_DeptName") <> "" Then .TextMatrix(iLoop, 16) = adrsDept("T_DeptName")
                    End If
                 End If
                 If adrsDtls("N_ConfigSno") <> "" Then .TextMatrix(iLoop, 20) = adrsDtls("N_ConfigSno")
                 If adrsDtls("T_HostId") <> "" Then .TextMatrix(iLoop, 22) = adrsDtls("T_HostId")
                 If adrsDtls("N_NoEngineer") <> "" Then .TextMatrix(iLoop, 11) = adrsDtls("N_NoEngineer")
                 If adrsDtls("T_BillLocation") <> "" Then .TextMatrix(iLoop, 23) = adrsDtls("T_BillLocation")
                 If adrsDtls("T_BillLocationCode") <> "" Then .TextMatrix(iLoop, 24) = adrsDtls("T_BillLocationCode")
                 If adrsDtls("N_NoEngineer") <> "" Then .TextMatrix(iLoop, 25) = adrsDtls("N_NoEngineer")
                 If adrsDtls("T_SiteName") <> "" Then .TextMatrix(iLoop, 26) = adrsDtls("T_SiteName")
                 If adrsDtls("T_Skillset") <> "" Then .TextMatrix(iLoop, 27) = adrsDtls("T_Skillset")
                 If adrsDtls("N_AMCValue") <> "" Then .TextMatrix(iLoop, 28) = adrsDtls("N_AMCValue")
                 If adrsDtls("T_MachineModel") <> "" Then .TextMatrix(iLoop, 29) = adrsDtls("T_MachineModel")
                                          
                        If adrsDtls("divi") <> "" Then .TextMatrix(iLoop, 30) = adrsDtls("divi")
                       ' ,a.t_oem_refno,a.t_oem_helpline,
                       If adrsDtls("f_backline") <> "" Then
                       If adrsDtls("f_backline") = "Y" Then .TextMatrix(iLoop, 31) = "Yes"
                        If adrsDtls("f_backline") = "N" Then .TextMatrix(iLoop, 31) = "No"
                       End If
                       If adrsDtls("t_oem_vendor") <> "" Then .TextMatrix(iLoop, 32) = adrsDtls("t_oem_vendor")
                       If adrsDtls("t_oem_refno") <> "" Then .TextMatrix(iLoop, 33) = adrsDtls("t_oem_refno")
                        If adrsDtls("t_oem_helpline") <> "" Then .TextMatrix(iLoop, 34) = adrsDtls("t_oem_helpline")
                        If adrsDtls("d_enddate") <> "" Then .TextMatrix(iLoop, 35) = adrsDtls("d_enddate")
                        If adrsDtls("t_resp") <> "" Then .TextMatrix(iLoop, 36) = adrsDtls("t_resp")
                         If adrsDtls("t_resl") <> "" Then .TextMatrix(iLoop, 37) = adrsDtls("t_resl")
                           If adrsDtls("t_slatype") <> "" Then .TextMatrix(iLoop, 38) = adrsDtls("t_slatype")
                           If adrsDtls("chdflg") <> "" Then .TextMatrix(iLoop, 39) = adrsDtls("chdflg")
                           If adrsDtls("sdt") <> "" Then .TextMatrix(iLoop, 40) = Format(adrsDtls("sdt"), "dd/MMM/yyyy")
                           If adrsDtls("edt") <> "" Then .TextMatrix(iLoop, 41) = Format(adrsDtls("edt"), "dd/MMM/yyyy")
                           If adrsDtls("d_rptdate") <> "" Then .TextMatrix(iLoop, 42) = Format(adrsDtls("d_rptdate"), "dd/MMM/yyyy")
                           If adrsDtls("t_conflag") <> "" Then .TextMatrix(iLoop, 43) = adrsDtls("t_conflag")
                 .row = iLoop
                 .Col = 2
'                 Set msfEntryDtl.CellPicture = LoadPicture(App.Path & "\PIC\Help.bmp")
                 Set msfEntryDtl.CellPicture = mdifrmCSMS.imlClaspAction.ListImages("HelpDtl").Picture
                 adrsDtls.MoveNext
            End With
        Next iLoop
    End If
    
    If adrsBill.RecordCount > 0 Then
       adrsBill.MoveFirst
       For iLoop = 0 To adrsBill.RecordCount - 1
           If iLoop > 0 Then Call doAddCtrls
           If adrsBill("T_BillLocName") <> "" Then txtBillSupLoc(iLoop) = adrsBill("T_BillLocName")
           If adrsBill("T_BillLocCode") <> "" Then txtBillSupLoc(iLoop).Tag = adrsBill("T_BillLocCode")

           If adrsBill("N_BillingNo") <> "" Then txtBillSNo(iLoop) = adrsBill("N_BillingNo")
           If adrsBill("D_From") <> "" Then txtFrDate(iLoop) = Format(adrsBill("D_From"), glblDateFormat)
           If adrsBill("D_To") <> "" Then txtToDate(iLoop) = Format(adrsBill("D_To"), glblDateFormat)
           If adrsBill("D_DueDate") <> "" Then txtPayDate(iLoop) = Format(adrsBill("D_DueDate"), glblDateFormat)
           If adrsBill("N_Amount") <> "" Then txtAmount(iLoop) = adrsBill("N_Amount")
           If Mid(txtPayMode, 1, 2) = "PP" Then
              Call doLockCntrls(iLoop, False)
           Else
              Call doLockCntrls(iLoop, True)
           End If
           adrsBill.MoveNext
       Next iLoop
    End If
    
    If adrsSun.RecordCount > 0 Then
       adrsSun.MoveFirst
       With msfSundtls
            For iLoop = 1 To adrsSun.RecordCount
               .Rows = .Rows + 1
               If adrsSun("N_AmcConfigSNo") <> "" Then .TextMatrix(iLoop, 1) = adrsSun("N_AmcConfigSNo")  ' Sr No Corr First Dtls
               .TextMatrix(iLoop, 2) = iLoop
               If adrsSun("T_MachineModelname") <> "" Then .TextMatrix(iLoop, 3) = adrsSun("T_MachineModelname")      ' Model
               If adrsSun("T_Machinenumber") <> "" Then .TextMatrix(iLoop, 4) = adrsSun("T_Machinenumber")        ' M/C No
               If adrsSun("T_HostId") <> "" Then .TextMatrix(iLoop, 5) = adrsSun("T_HostId")      ' Host Id
               If adrsSun("T_ServiceType") <> "" Then .TextMatrix(iLoop, 6) = adrsSun("T_ServiceType")  ' Service Type
               If adrsSun("D_AMCStartDate") <> "" Then .TextMatrix(iLoop, 7) = Format(adrsSun("D_AMCStartDate"), glblDateFormat) ' Warr St Date
               If adrsSun("N_AMCPeriod") <> "" Then .TextMatrix(iLoop, 8) = adrsSun("N_AMCPeriod") ' No Of Months
               If adrsSun("D_AMCExpiryDate") <> "" Then .TextMatrix(iLoop, 9) = Format(adrsSun("D_AMCExpiryDate"), glblDateFormat) ' Warr End Date
               adrsSun.MoveNext
            Next iLoop
       End With
    End If

    strsql = " Select n_srno,T_Location,T_LocCode,N_BillAmt,T_BillLocation,T_BillLocationCode " & _
             " From tbl_Amc_LocBill_Ho Where n_recordid=" & txtAmcContractNumber.Tag & " " & _
             " Order By n_srno"
    Call doSqlSelect(strsql, adrsLocBill)
    If adrsLocBill.RecordCount > 0 Then
       For iLoop = 0 To adrsLocBill.RecordCount - 1
           If iLoop > 0 Then Call doAddLocCtrls
           txtLocNo(iLoop) = iLoop + 1
           txtLocNo(iLoop).Tag = adrsLocBill("n_srno")
           txtLoc(iLoop) = adrsLocBill("T_Location")
           txtLoc(iLoop).Tag = adrsLocBill("T_LocCode")
           txtAmt(iLoop) = adrsLocBill("N_BillAmt")
           txtBillLoc(iLoop) = adrsLocBill("T_BillLocation")
           txtBillLoc(iLoop).Tag = adrsLocBill("T_BillLocationCode")
           adrsLocBill.MoveNext
       Next iLoop
    End If

strsql = " select distinct b.deliverable From tbl_deliverupd as a,tbl_deliverables as b Where a.deliver_code = b.delivercode and a.t_contractno ='" & strConNo & "'"
       Call doSqlSelect(strsql, adrsdeliver)

If adrsdeliver.RecordCount > 0 Then
adrsdeliver.MoveFirst
Do While Not adrsdeliver.EOF
deliverbls = deliverbls & "," & adrsdeliver!deliverable
adrsdeliver.MoveNext
Loop
deliverbls = Right(deliverbls, Len(deliverbls) - 1)
End If
txt_delivbls = deliverbls

frmdeliverables.Show
    frmdeliverables.Hide
    Call frmdeliverables.doseldeliverablesupd

Set adrsdeliver = Nothing
Set adrsLocBill = Nothing
Set adrsHeader = Nothing
Set adrsDtls = Nothing
Set adrsBill = Nothing
Set adrsSun = Nothing
'Set adrsdeliver = Nothing
End Function


Private Sub cmdAll_Click()
Dim introw As Integer
Dim iLoop As Integer
Dim jLoop As Integer
    If msfDisplayDtl.Rows > 0 Then
       For iLoop = 1 To msfDisplayDtl.Rows - 1
           introw = iLoop
            
           If msfDisplayDtl.TextMatrix(introw, 18) = "CON" Then
               GoTo 100
           ElseIf msfDisplayDtl.TextMatrix(introw, 18) = "CAN" Then
               GoTo 100
           End If
            
           For jLoop = 1 To msfEntryDtl.Rows - 1
               If msfDisplayDtl.TextMatrix(introw, 2) = msfEntryDtl.TextMatrix(jLoop, 1) And msfDisplayDtl.TextMatrix(introw, 3) = msfEntryDtl.TextMatrix(jLoop, 19) Then
                  GoTo 100
               End If
           Next jLoop
           Call doAssignAllFlex(iLoop)
100:   Next iLoop
    End If
    
End Sub

Private Function doAssignAllFlex(intLoop As Integer)
Dim strTypeFlag As String
Dim strRenFlag As String
Dim introw As Integer
Dim iLoop As Integer

If optNew = True Then
   strTypeFlag = "New"
   strRenFlag = "N"
ElseIf optW2A = True Then
   strTypeFlag = "W2S"
   strRenFlag = "R"
ElseIf optA2A = True Then
   strTypeFlag = "S2S"
   strRenFlag = "R"
End If

introw = msfEntryDtl.Rows
iLoop = intLoop
   
    With msfEntryDtl
         
         .Rows = msfEntryDtl.Rows + 1
         .TextMatrix(introw, 0) = iLoop
         .TextMatrix(introw, 1) = msfDisplayDtl.TextMatrix(iLoop, 2) '  Conversion Record Id
         .TextMatrix(introw, 2) = ""
         .TextMatrix(introw, 3) = strTypeFlag
         If UCase(msfDisplayDtl.TextMatrix(iLoop, 16)) = "TPM" Then
            .TextMatrix(introw, 4) = "AMC"
         Else
            .TextMatrix(introw, 4) = msfDisplayDtl.TextMatrix(iLoop, 16)
         End If
         .TextMatrix(introw, 5) = msfDisplayDtl.TextMatrix(iLoop, 17)
         .TextMatrix(introw, 6) = msfDisplayDtl.TextMatrix(iLoop, 5)
         .TextMatrix(introw, 7) = msfDisplayDtl.TextMatrix(iLoop, 6)
         .TextMatrix(introw, 8) = msfDisplayDtl.TextMatrix(iLoop, 7)
         .TextMatrix(introw, 9) = msfDisplayDtl.TextMatrix(iLoop, 8)
         
         .TextMatrix(introw, 10) = msfDisplayDtl.TextMatrix(iLoop, 9)
         .TextMatrix(introw, 11) = msfDisplayDtl.TextMatrix(iLoop, 10)
         .TextMatrix(introw, 12) = msfDisplayDtl.TextMatrix(iLoop, 11)
         .TextMatrix(introw, 13) = strRenFlag
         .TextMatrix(introw, 14) = msfDisplayDtl.TextMatrix(iLoop, 12)
         .TextMatrix(introw, 15) = msfDisplayDtl.TextMatrix(iLoop, 13)
         .TextMatrix(introw, 16) = msfDisplayDtl.TextMatrix(iLoop, 4)
         .TextMatrix(introw, 17) = msfDisplayDtl.TextMatrix(iLoop, 14)
         .TextMatrix(introw, 18) = msfDisplayDtl.TextMatrix(iLoop, 15)
         .TextMatrix(introw, 19) = msfDisplayDtl.TextMatrix(iLoop, 3)  'Con SrNo
         .TextMatrix(introw, 21) = msfDisplayDtl.TextMatrix(iLoop, 19)  'Host Id
                  
         ''''''''
         If strTypeFlag = "W2S" Then
            .TextMatrix(introw, 22) = txtOrgLoc 'bill loc
            .TextMatrix(introw, 23) = lblOrgLoc.Tag 'bill loc code
            .TextMatrix(introw, 27) = 0
         Else
            .TextMatrix(introw, 22) = msfDisplayDtl.TextMatrix(iLoop, 20) 'bill loc
            .TextMatrix(introw, 23) = msfDisplayDtl.TextMatrix(iLoop, 21) 'bill loc code
            .TextMatrix(introw, 27) = msfDisplayDtl.TextMatrix(iLoop, 25) 'amc value
         End If
         .TextMatrix(introw, 24) = msfDisplayDtl.TextMatrix(iLoop, 22) 'no of eng
         .TextMatrix(introw, 25) = msfDisplayDtl.TextMatrix(iLoop, 23) 'site name
         .TextMatrix(introw, 26) = msfDisplayDtl.TextMatrix(iLoop, 24) 'skill set
         .TextMatrix(introw, 28) = msfDisplayDtl.TextMatrix(iLoop, 26) 'amc value
         .row = .Rows - 1
         .Col = 2
'         Set msfEntryDtl.CellPicture = LoadPicture(App.Path & "\PIC\Help.bmp")
         Set msfEntryDtl.CellPicture = mdifrmCSMS.imlClaspAction.ListImages("HelpDtl").Picture
         
    End With
End Function


Private Sub cmdCancel_Click()
    fraAMCType.Visible = False
    Call doRemoveCntrl
    Call doDelLocCntrl
    cbo_Clari.ListIndex = -1
    cbo_oe.ListIndex = -1
    cbo_Penalty.ListIndex = -1
'    Call doRemoveSunCntrl
    If strMode = "VIEW" Then Call doUnlockme
    msfEntryDtl.Rows = 1
    msfDisplayDtl.Rows = 1
    msfDelDtls.Rows = 1
    msfSundtls.Rows = 1
     cbo_dum.ListIndex = 1
End Sub

Private Sub cmdCancelModify_Click()
    Call doUnlockfrm(Me)
    fraModify.Visible = False
    SSTAmc.Enabled = True
    
End Sub

Private Sub cmdDel_Click()



Dim i As Integer
Dim X As Integer
Dim ind As Integer
Dim curr, upto As Integer
Dim tmp As Integer
Dim chkrow As Integer
chkrow = 0

curr = msfEntryDtl.row
upto = msfEntryDtl.RowSel
tmp = upto
If curr <= upto Then
X = msfEntryDtl.row
Else
upto = curr
curr = tmp
X = curr
End If

ind = 1
For i = curr To upto ' 24 to 27
If i = X Then
chkrow = i
If chkrow = 0 Then
Exit Sub
End If
msfEntryDtl.FixedRows = 0
msfEntryDtl.RemoveItem (chkrow)
Else
chkrow = i - ind
If chkrow = 0 Then
Exit Sub
End If
msfEntryDtl.FixedRows = 0
msfEntryDtl.RemoveItem (chkrow)
ind = ind + 1
End If
Next i

msfEntryDtl.Rows = msfEntryDtl.Rows + 1
msfEntryDtl.FixedRows = 1
msfEntryDtl.Rows = msfEntryDtl.Rows - 1
End Sub

'Private Sub cmdInsert_Click()
'    Call dofrmPosition(frmNewCustomer, "MN103")
'End Sub

Private Sub cmdok_Click()

Dim dblAmount As Double
Dim dblLocAmount As Double
Dim dblAmcAmount As Double
Dim iLoop As Integer
Dim jLoop As Integer
Dim chkflag As Integer
 Dim i As Integer
 Dim cntfmsflexi As Integer
  Dim cntfmsrecdset As Integer
 Dim strsql As String
 Dim fmschk As New ADODB.Recordset
 'MsgBox udtUserInfo.userId
    dblAmount = 0
    If getformValidate(Me, txtCustomerName, txtOrgLoc, txtPayMode, txtContractValue, cboOLSR, txtBillValue, txtNoOfMonths) = False Then
       SSTAmc.Tab = 0
       Exit Sub
    End If
'''SAN STARTS
cntfmsrecdset = 0
cntfmsflexi = 0
    strsql = "select t_res_cnt from tbl_budget where t_amccontractnumber = '" & txtAmcContractNumber & "'"
    Call doSqlSelect(strsql, fmschk)

    If fmschk.RecordCount > 0 Then
    cntfmsrecdset = fmschk("t_res_cnt")
    End If
 Set fmschk = Nothing
  If msfEntryDtl.Rows > 1 Then
       For iLoop = 1 To msfEntryDtl.Rows - 1
          If msfEntryDtl.TextMatrix(iLoop, 4) = "FMS" Then
          cntfmsflexi = cntfmsflexi + Val(msfEntryDtl.TextMatrix(iLoop, 25))
          End If
       Next iLoop
    End If
       If cntfmsflexi <> cntfmsrecdset Then
       MsgBox "Sum of Total  FMS assets should be Equal to number os resource count in budget database Resource count in Budget database is " & cntfmsrecdset
       Exit Sub
       End If
      ''SAN ENDS
    If msfEntryDtl.Rows > 1 Then
       For iLoop = 1 To msfEntryDtl.Rows - 1
           If (msfEntryDtl.TextMatrix(iLoop, 11) <> txtOrgLoc And txtOrgLoc <> txtOrgLoc) Then
              Call doMsgDisplay("ASSL9999", "Originating Location Should Be " & udtsourceInfo.strSourceName)
              SSTAmc.Tab = 0
              If txtOrgLoc.Enabled = True Then txtOrgLoc.SetFocus
              Exit Sub
           End If
       Next iLoop
    End If
    If udtUserInfo.userId <> "kalai" Then
    If cboResponse.Text = "" And cbo_oe.ListIndex = 0 And cbo_Clari.ListIndex = 1 Then
    MsgBox "Please Enter Response Time"
    Exit Sub
    End If
    If cboResolution.Text = "" And cbo_oe.ListIndex = 0 And cbo_Clari.ListIndex = 1 Then
    MsgBox "Please Enter Resolution Time"
    cboResponse.SetFocus
    Exit Sub
    End If
    If Val(cboResolution.Text) <= Val(cboResponse.Text) And cbo_oe.ListIndex = 0 And cbo_Clari.ListIndex = 1 Then
    MsgBox "Resolution Time should be greater than Response Time"
    cboResolution.SetFocus
    Exit Sub
    End If
    End If
     If cbo_oe.ListIndex = -1 Then
       Call doMsgDisplay("ASSL2025", "OE Received Yes/No ")
     cbo_oe.SetFocus
     Exit Sub
    End If
'    If cbo_Clari.ListIndex = -1 Then
'       Call doMsgDisplay("ASSL2025", "Clarification Required  Yes/No ")
'     cbo_Clari.SetFocus
'     Exit Sub
'    End If
'    chkflag = 0
'    For i = 1 To lstvwdelivarables.ListItems.count
'        If lstvwdelivarables.ListItems(i).Checked = True Then
'        chkflag = 1
'        End If
'        'lstvwdelivarables.ListItems(i).SubItems(1) = adrsdeliver!Deliver_code
'
'         'lstvwdelivarables.ListItems(i).SubItems(1)
'          'strsql = "insert into tbl_deliverupd(t_contractno,Deliver_code) values('" & txtAmcContractNumber & "','" & lstvwdelivarables.ListItems(i).SubItems(1) & "')"
'          'Call doSqlInsert(strsql)
'       ' End If
'       Next
If udtUserInfo.userId <> "kalai" Then
      If Len(txt_delivbls) = 0 And cbo_oe.ListIndex = 0 And cbo_Clari.ListIndex = 1 Then
      MsgBox "Please Enter Deliverables"
      frmdeliverables.Show
      Exit Sub
      End If
    End If
'    If Trim(txtOrgLoc) = udtsourceInfo.strSourceName Then
'        For iLoop = 0 To txtLoc.count - 1
'            If Trim(txtLoc(iLoop)) = "" Then
'               Call doMsgDisplay("ASSL2009", "Location", "Empty")
'               If txtLoc(iLoop).Enabled = True Then txtLoc(iLoop).SetFocus
'               Exit Sub
'            ElseIf Trim(txtAmt(iLoop)) = "" Then
'               Call doMsgDisplay("ASSL2009", "Amount", "Empty")
'               If txtAmt(iLoop).Enabled = True Then txtAmt(iLoop).SetFocus
'               Exit Sub
''            ElseIf Trim(txtBillLoc(iLoop)) = "" Then
''               Call doMsgDisplay("ASSL2009", "Billing Location", "Empty")
''               If txtBillLoc(iLoop).Enabled = True Then txtBillLoc(iLoop).SetFocus
''               Exit Sub
'            End If
'        Next iLoop
'    End If
    
    dblLocAmount = 0
'    If Trim(txtOrgLoc) = udtsourceInfo.strSourceName Then
'        For iLoop = 0 To txtLoc.count - 1
'            dblLocAmount = dblLocAmount + Val(txtAmt(iLoop))
'        Next iLoop
'
'        If dblLocAmount < Val(txtContractValue) Then
'           Call doMsgDisplay("ASSL9999", "Total Amount Should Be Equal To Contract Amount")
'           If txtAmt(txtAmt.count - 1).Enabled = True Then txtAmt(txtAmt.count - 1).SetFocus
'           Exit Sub
'        End If
'    End If
    If udtUserInfo.userId <> "kalai" Then

    If msfEntryDtl.Rows = 1 And cbo_oe.ListIndex = 0 And cbo_Clari.ListIndex = 1 Then
       Call doMsgDisplay("ASSL9999", "Enter The Machine Details")
       SSTAmc.Tab = 1
       Exit Sub
    End If
    End If
'    For iLoop = 1 To msfEntryDtl.Rows - 1
'        If Trim(msfEntryDtl.TextMatrix(iLoop, 22)) = "" Then
'           Call doMsgDisplay("ASSL9999", "Enter The Billing Location Of Record " & iLoop)
'           Exit Sub
'        ElseIf Trim(msfEntryDtl.TextMatrix(iLoop, 27)) = "" Then
'           Call doMsgDisplay("ASSL9999", "Enter The AMC Value Of Record " & iLoop)
'           Exit Sub
'        End If
'    Next iLoop
    
'''''''''''''''''''''''
' kept pending for installation
    
    
'    For iLoop = 0 To txtLoc.count - 1
'        dblLocAmount = 0
'        If txtBillLoc(iLoop) = udtsourceInfo.strSourceName Then
    '        For jLoop = 1 To msfEntryDtl.Rows - 1
    '            If txtLoc(iLoop) = msfEntryDtl.TextMatrix(jLoop, 11) Then
    '               dblLocAmount = dblLocAmount + Val(msfEntryDtl.TextMatrix(jLoop, 27))
    '            End If
    '        Next jLoop
    '        If dblLocAmount <> Val(txtAmt(iLoop)) Then
    '           Call doMsgDisplay("ASSL9999", "Total Amount Is Not Matching For The Location " & txtLoc(iLoop))
    '           Exit Sub
    '        End If
    '    end if
'    Next iLoop
'    dblAmcAmount = 0
'    For iLoop = 1 To msfEntryDtl.Rows - 1
'        dblAmcAmount = dblAmcAmount + msfEntryDtl.TextMatrix(iLoop, 27)
'    Next iLoop
'
'    If txtOrgLoc = udtsourceInfo.strSourceName Then
'       If Val(txtContractValue) <> dblAmcAmount Then
'          Call doMsgDisplay("ASSL9999", "Total Amount Should be Equal To Contract Value ")
'          Exit Sub
'       End If
'    Else
'       If Val(txtBillValue) <> dblAmcAmount Then
'          Call doMsgDisplay("ASSL2021", "Total Amount ", "Billing Amount")
'          Exit Sub
'       End If
'    End If
    
    
    
' kept pending for installation
''''''''''''''''''''''''''''''''
    
'    Sun Validation
    
'    For iLoop = 1 To msfEntryDtl.Rows - 1
'        If UCase(msfEntryDtl.TextMatrix(iLoop, 6)) = "SUN" Then
'           For jLoop = 1 To msfSundtls.Rows - 1
'               If msfEntryDtl.TextMatrix(iLoop, 0) = msfSundtls.TextMatrix(jLoop, 1) Then GoTo 100
'           Next jLoop
'           Call doMsgDisplay("ASSL9999", "Enter The Contract Details And Service Type Of Record " & iLoop)
'           Exit Sub
'        End If
'100: Next iLoop

'    If Mid(txtPayMode, 1, 2) = "PP" Then
'       For iLoop = 0 To txtFrDate.count - 1
'           If Trim(txtFrDate(iLoop)) = "" Then
'              Call doMsgDisplay("ASSL2025", "From Date")
'              SSTAmc.Tab = 2
'              If txtFrDate(iLoop).Enabled = True Then txtToDate(iLoop).SetFocus
'              Exit Sub
'           ElseIf Trim(txtToDate(iLoop)) = "" Then
'              Call doMsgDisplay("ASSL2025", "To Date")
'              SSTAmc.Tab = 2
'              If txtToDate(iLoop).Enabled = True Then txtToDate(iLoop).SetFocus
'              Exit Sub
'           ElseIf Trim(txtAmount(iLoop)) = "" Then
'              Call doMsgDisplay("ASSL2025", "Amount ")
'              SSTAmc.Tab = 2
'              If txtAmount(iLoop).Enabled = True Then txtAmount(iLoop).SetFocus
'              Exit Sub
'           ElseIf Trim(txtPayDate(iLoop)) = "" Then
'              Call doMsgDisplay("ASSL2025", "Payment Date ")
'              SSTAmc.Tab = 2
'              If txtPayDate(iLoop).Enabled = True Then txtPayDate(iLoop).SetFocus
'              Exit Sub
'           End If
'           dblAmount = dblAmount + Val(txtAmount(iLoop))
'        Next iLoop
'        If Val(txtBillValue) > dblAmount Then
'           Call doMsgDisplay("ASSL9999", "Total Amount Should Be Equal To " & Val(txtBillValue))
'           If txtAmount(txtAmount.count - 1).Enabled = True Then txtAmount(txtAmount.count - 1).SetFocus
'           Exit Sub
'        End If
'        'MsgBox txtToDate(txtAmount.count - 1)
'        If Format(txtToDate(txtAmount.count - 1), glblDateFormat) <> Format(dtpAmcEndDate, glblDateFormat) Then
'           Call doMsgDisplay("ASSL9999", "Max Date Should Be Equal To " & Format(dtpAmcEndDate, glblDateFormat))
'           If txtToDate(txtAmount.count - 1).Enabled = True Then txtToDate(txtAmount.count - 1).SetFocus
'           Exit Sub
'        End If
'    End If
    
    
Dim checkdup As String
    Dim intg, j As Integer
    checkdup = ""
    intg = 0
    For i = 1 To msfEntryDtl.Rows - 1
    If Trim(msfEntryDtl.TextMatrix(i, 9)) <> "" Then
    For j = 1 To msfEntryDtl.Rows - 1
    If Trim(msfEntryDtl.TextMatrix(i, 9)) = Trim(msfEntryDtl.TextMatrix(j, 9)) Then
        intg = intg + 1
    End If
    Next j
    If intg > 1 Then
    MsgBox Trim(msfEntryDtl.TextMatrix(i, 9)) & " Is Duplicated!"
    Exit Sub
    End If
    intg = 0
    End If
    Next i
    
    Dim str As String
    str = MsgBox("You want to assign engineer for this customer?", vbYesNo, "Assign Customer Engineer")
    outcont = ""
    
    If str = "6" Then
    outcont = txtAmcContractNumber.Text
    'outid = txtAmcContractNumber.Tag
    frm_cust_eng.Show
    Else
    
    If strMode = "INSERT" Then
       If doDbInsert = True Then
          Call doMsgDisplay("ASSL2015", "Inserted")
          Call doLoadData("SeverDate")
       Else
          Exit Sub
       End If
    ElseIf strMode = "MODIFY" Then
       If doDbInsert = True Then
          Call doMsgDisplay("ASSL2015", "Updated")
          Call doLoadData("SeverDate")
       Else
          Exit Sub
       End If
    End If
    
    fraAMCType.Visible = False
    Call doRemoveCntrl
    Call doDelLocCntrl
    msfEntryDtl.Rows = 1
    msfDisplayDtl.Rows = 1
    msfDelDtls.Rows = 1
'    lvwAmc.ListItems.Clear
    msfSundtls.Rows = 1
    If strMode = "VIEW" Then Call doUnlockme
    End If
End Sub
Public Sub after_eng()
If strMode = "INSERT" Then
       If doDbInsert = True Then
          Call doMsgDisplay("ASSL2015", "Inserted")
          Call doLoadData("SeverDate")
       Else
          Exit Sub
       End If
    ElseIf strMode = "MODIFY" Then
       If doDbInsert = True Then
          Call doMsgDisplay("ASSL2015", "Updated")
          Call doLoadData("SeverDate")
       Else
          Exit Sub
       End If
    End If
    
    fraAMCType.Visible = False
    Call doRemoveCntrl
    Call doDelLocCntrl
    msfEntryDtl.Rows = 1
    msfDisplayDtl.Rows = 1
    msfDelDtls.Rows = 1
'    lvwAmc.ListItems.Clear
    msfSundtls.Rows = 1
    If strMode = "VIEW" Then Call doUnlockme
End Sub
Private Function doDbInsert() As Boolean
Dim adrsamcheader As New ADODB.Recordset
Dim adrsamcdept As New ADODB.Recordset
Dim iLoop As Integer
Dim strsql As String
Dim strSlaType As String
Dim strdtlslatype As String
Dim strOlsrFlag As String
Dim strConFlag As String
Dim strTypeFlag As String
Dim deliverbls As String
If optNew = True Then
   strTypeFlag = "New"
ElseIf optW2A = True Then
   strTypeFlag = "W2S"
ElseIf optA2A = True Then
   strTypeFlag = "S2S"
End If

    If cboSlaType.ListIndex = 0 Then strSlaType = "N"
    If cboSlaType.ListIndex = 1 Then strSlaType = "S"
    

    On Error GoTo ERR_HANDLER
    adcnDb.BeginTrans
    
    Call doReplaceQuotes(Me)
    If strMode = "INSERT" Then
       Call doDocgen("AMC", True)
       txtAmcContractNumber = udtdocInfo.docNo
       txtAmcContractNumber.Tag = udtdocInfo.docRecordNo
    ElseIf strMode = "MODIFY" Then
       If msfDelDtls.Rows > 1 Then
          For iLoop = 1 To msfDelDtls.Rows - 1
              If msfDelDtls.TextMatrix(iLoop, 2) = "S2S" Then
                 strsql = " Update  Tbl_Amc_Detail_Ho Set T_conflag ='N' ,T_year = '" & Year(glblServerDate) & "', " & _
                    " D_Condate = Null " & _
                    " ,userid = '" & udtUserInfo.userId & "'" & _
                    " Where  n_recordid = " & Val(msfDelDtls.TextMatrix(iLoop, 0)) & " AND " & _
                    " N_AmcConfigSNo = " & Val(msfDelDtls.TextMatrix(iLoop, 1)) & " "
                 Call doSqlUpdate(strsql)
                     
                 strsql = " Update  Tbl_Amc_Header_ho Set D_updateddate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & "," & _
                    " T_year = '" & Year(glblServerDate) & "'" & _
                    " ,userid = '" & udtUserInfo.userId & "'" & _
                    "  Where  " & _
                    " n_recordid = " & Val(msfDelDtls.TextMatrix(iLoop, 0)) & ""
                 Call doSqlUpdate(strsql)
                     
                  'In Case of W2S Update amc Table
              ElseIf msfDelDtls.TextMatrix(iLoop, 2) = "W2S" Then
                 strsql = " Update  Tbl_installation_OldConfiguration Set T_conflag ='N' ,T_year = '" & Year(glblServerDate) & "', " & _
                    " D_condate = Null " & _
                    " ,userid = '" & udtUserInfo.userId & "'" & _
                    " Where  n_recordid = " & Val(msfDelDtls.TextMatrix(iLoop, 0)) & " AND " & _
                    " N_ICConfigNo = " & Val(msfDelDtls.TextMatrix(iLoop, 1)) & " "
                 Call doSqlUpdate(strsql)
                
                 strsql = " Update  Tbl_installation Set D_updateddate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & "," & _
                    " T_year = '" & Year(glblServerDate) & "' " & _
                    " ,userid = '" & udtUserInfo.userId & "'" & _
                    " Where  " & _
                    " n_recordid = " & Val(msfDelDtls.TextMatrix(iLoop, 0)) & ""
                 Call doSqlUpdate(strsql)
              End If
          Next iLoop
       End If
       
       If msfEntryDtl.Rows >= 1 Then
       strsql = " Delete From Tbl_Amc_Detail_Ho Where n_recordid =" & Val(txtAmcContractNumber.Tag) & ""
       Call doSqlDelete(strsql)
       End If
       strsql = " select * from Tbl_Amc_Header_ho where n_recordid =" & Val(txtAmcContractNumber.Tag) & ""
       Call doSqlSelect(strsql, adrsamcheader)
       Dim amctype As String
       Dim conflag As String
       Dim billflag As String
       Dim spectrum As String
       Dim brno As String
       Dim cancelcode As String
       Dim sysdate As Date
       Dim sun As String
       Dim backlnNo As String
       Dim bkdby As String
       Dim esd As String
       Dim gsd As String
       Dim gsdper As String
       Dim esdper As String
       Dim instl As String
       Dim baseval As String
       Dim taxval As String
       Dim taxtyp As String
       Dim renrem As String
       Dim contold As String
       Dim wct As Double
       Dim backline As String
    Dim ker_per As String
 Dim tnn_per As String
 Dim ban_per As String
 Dim hyd_per As String
 Dim kol_per As String
Dim pun_per As String
Dim mum_per As String
Dim guj_per As String
Dim del_per As String
Dim tns_per As String
Dim b2b As Double

Dim base_cpy As Double
Dim mstg1 As String
Dim mstg1_val As Double
Dim mstg2 As String
Dim mstg2_val As Double
Dim mstg3 As String
Dim mstg3_val As Double
Dim mstg4 As String
Dim mstg4_val As Double
Dim mstg5 As String
Dim mstg5_val As Double

Dim mstg6 As String
Dim mstg6_val As Double

Dim mstg7 As String
Dim mstg7_val As Double

Dim mstg8 As String
Dim mstg8_val As Double

Dim mstg9 As String
Dim mstg9_val As Double


Dim mstg10 As String
Dim mstg10_val As Double



Dim ats_per As Integer
Dim wty_prd As Integer
Dim tent_st_dt As String
Dim go_live_dt As String
Dim cur As String
Dim divp As String

Dim Ordgp As String
Dim bidcat As String
Dim prodat As String
Dim islval As Long
Dim bkd As String
Dim act As String
Dim crm As String
Dim delmgr As String
Dim delmgr_code As String
delmgr = ""
delmgr_code = ""
bkd = ""
act = ""
crm = ""
islval = 0
 base_cpy = 0
 mstg1 = ""
 mstg1_val = 0
 mstg2 = ""
 mstg2_val = 0
 mstg3 = ""
 mstg3_val = 0
 mstg4 = ""
mstg4_val = 0
 mstg5 = ""
 mstg5_val = 0
 
  mstg6 = ""
 mstg6_val = 0
  mstg7 = ""
 mstg7_val = 0
  mstg8 = ""
 mstg8_val = 0
  mstg9 = ""
 mstg9_val = 0
  mstg10 = ""
 mstg10_val = 0
 ats_per = 0
 wty_prd = 0
 tent_st_dt = ""
 go_live_dt = ""
 cur = ""
 divp = ""

Ordgp = ""
bidcat = ""
prodat = ""
ker_per = ""
tnn_per = ""
 ban_per = ""
hyd_per = ""
  kol_per = ""
 pun_per = ""
 mum_per = ""
guj_per = ""
del_per = ""
tns_per = ""
backline = ""
Dim ker_eng As String
Dim tnn_eng As String
 Dim ban_eng As String
 Dim hyd_eng As String
 Dim kol_eng As String
Dim pun_eng As String
Dim mum_eng As String
Dim guj_eng As String
Dim del_eng As String
Dim tns_eng As String
Dim olsrno As String
Dim expect_rendt As String
Dim propo_dt As String
Dim t_acctmgr As String
Dim d_cancel As String
Dim nbtm As String
Dim dtrcd As String
Dim credit_str As String
Dim csd_str As String
Dim canres As String
Dim contno As String
Dim contemail As String
Dim contnm As String
Dim sitestk As String
Dim dummy_dt As String
Dim asst_bill As String
't_practi_code
't_verti_code
Dim end_cust_code As String
Dim cust_branch As String
Dim practices As String
Dim practi_code As String
Dim oldformno As String
end_cust_code = ""
cust_branch = ""
practices = ""
't_practi_code
't_verti_code
practi_code = ""
oldformno = ""
asst_bill = ""
credit_str = "null"
csd_str = "null"
dtrcd = ""
d_cancel = ""
nbtm = ""
expect_rendt = ""
propo_dt = ""
t_acctmgr = ""
ker_eng = ""
tnn_eng = ""
 ban_eng = ""
hyd_eng = ""
  kol_eng = ""
 pun_eng = ""
 mum_eng = ""
guj_eng = ""
del_eng = ""
tns_eng = ""
olsrno = ""
      baseval = ""
       taxval = ""
       taxtyp = ""
       backlnNo = ""
       bkdby = ""
       amctype = ""
       conflag = ""
       billflag = ""
       spectrum = ""
       renrem = ""
       brno = ""
       cancelcode = ""
       'sysdate = ""
       sun = ""
       esd = ""
       gsd = ""
       gsdper = ""
       esdper = ""
       instl = ""
       contold = ""
       canres = ""
       wct = 0
       b2b = 0
       
       contno = ""
       contemail = ""
        contnm = ""
        sitestk = ""
        dummy_dt = ""
       If adrsamcheader!N_Basecontractvalue <> "" Then
       baseval = adrsamcheader!N_Basecontractvalue
       Else
       baseval = "Null"
       End If
       If adrsamcheader!ren_remarks <> "" Then
       renrem = adrsamcheader!ren_remarks
       End If
       If adrsamcheader!N_Taxvalue <> "" Then
       taxval = adrsamcheader!N_Taxvalue
       Else
       taxval = "Null"
       End If
       If adrsamcheader!T_taxtype <> "" Then
       taxtyp = adrsamcheader!T_taxtype
       End If
       
       If adrsamcheader!n_islval <> "" Then
       islval = adrsamcheader!n_islval
       Else
       islval = 0
       End If
        amctype = adrsamcheader!T_AmcType
        strTypeFlag = adrsamcheader!T_Conversiontype
       conflag = adrsamcheader!T_conflag
       billflag = adrsamcheader!t_billflag
       spectrum = adrsamcheader!t_spectrum
       brno = adrsamcheader!T_BrNo
       esd = adrsamcheader!esdvalue
       gsd = adrsamcheader!gsdvalue
       gsdper = adrsamcheader!gsdpercent
       esdper = adrsamcheader!esdpercent
       
       If adrsamcheader!ins <> "" Then
       instl = adrsamcheader!ins
       End If
       If adrsamcheader!t_cancel_reason_code <> "" Then
       cancelcode = adrsamcheader!t_cancel_reason_code
       End If
       sysdate = adrsamcheader!d_sysdate
       If adrsamcheader!t_cancel_reason_code <> "" Then
       sun = adrsamcheader!t_sun
       End If
       If adrsamcheader!backno <> "" Then
       backlnNo = adrsamcheader!backno
       End If
       If adrsamcheader!bookby <> "" Then
       bkdby = adrsamcheader!bookby
       End If
       If adrsamcheader!t_asst_bill <> "" Then
       asst_bill = adrsamcheader!t_asst_bill
       End If
       
       
       
       
       If adrsamcheader!t_endcust_code <> "" Then
       end_cust_code = adrsamcheader!t_endcust_code
       End If
       If adrsamcheader!t_cust_branch <> "" Then
       cust_branch = adrsamcheader!t_cust_branch
       End If
       If adrsamcheader!t_practices <> "" Then
       practices = adrsamcheader!t_practices
       End If
       If adrsamcheader!t_bkd_emp_code <> "" Then
        bkd = adrsamcheader!t_bkd_emp_code
        End If
        If adrsamcheader!t_Act_emp_code <> "" Then
        act = adrsamcheader!t_Act_emp_code
        End If
        If adrsamcheader!t_crmno <> "" Then
        crm = adrsamcheader!t_crmno
        End If
        If adrsamcheader!t_delmgr <> "" Then
        delmgr = adrsamcheader!t_delmgr
        End If
         If adrsamcheader!t_delmgr_code <> "" Then
            delmgr_code = adrsamcheader!t_delmgr_code
            End If
''t_practi_code
''t_verti_code
'practi_code = ""
'verti_code = ""
'oldformno
       If adrsamcheader!t_practi_code <> "" Then
       practi_code = adrsamcheader!t_practi_code
       End If
       If adrsamcheader!Old_format_contNo <> "" Then
       oldformno = adrsamcheader!Old_format_contNo
       End If
'       If adrsamcheader!t_verti_code <> "" Then
'       verti_code = adrsamcheader!t_verti_code
'       End If
       
       If adrsamcheader!oldcont <> "" Then
       contold = adrsamcheader!oldcont
       End If
       If Not IsNull(adrsamcheader!t_ker_per) Then ker_per = adrsamcheader!t_ker_per
        If Not IsNull(adrsamcheader!t_tnn_per) Then tnn_per = adrsamcheader!t_tnn_per
  If Not IsNull(adrsamcheader!t_ban_per) Then ban_per = adrsamcheader!t_ban_per
 If Not IsNull(adrsamcheader!t_hyd_per) Then hyd_per = adrsamcheader!t_hyd_per
   If Not IsNull(adrsamcheader!t_kol_per) Then kol_per = adrsamcheader!t_kol_per
  If Not IsNull(adrsamcheader!t_pun_per) Then pun_per = adrsamcheader!t_pun_per
  If Not IsNull(adrsamcheader!t_mum_per) Then mum_per = adrsamcheader!t_mum_per
 If Not IsNull(adrsamcheader!t_guj_per) Then guj_per = adrsamcheader!t_guj_per
 If Not IsNull(adrsamcheader!t_del_per) Then del_per = adrsamcheader!t_del_per
 If Not IsNull(adrsamcheader!t_tns_per) Then tns_per = adrsamcheader!t_tns_per
 If Not IsNull(adrsamcheader!t_ker_eng) Then ker_eng = adrsamcheader!t_ker_eng
 If Not IsNull(adrsamcheader!t_tnn_eng) Then tnn_eng = adrsamcheader!t_tnn_eng
  If Not IsNull(adrsamcheader!t_ban_eng) Then ban_eng = adrsamcheader!t_ban_eng
 If Not IsNull(adrsamcheader!t_hyd_eng) Then hyd_eng = adrsamcheader!t_hyd_eng
 If Not IsNull(adrsamcheader!t_kol_eng) Then kol_eng = adrsamcheader!t_kol_eng
  If Not IsNull(adrsamcheader!t_pun_eng) Then pun_eng = adrsamcheader!t_pun_eng
  If Not IsNull(adrsamcheader!t_mum_eng) Then mum_eng = adrsamcheader!t_mum_eng
 If Not IsNull(adrsamcheader!t_guj_eng) Then guj_eng = adrsamcheader!t_guj_eng
 If Not IsNull(adrsamcheader!t_del_eng) Then del_eng = adrsamcheader!t_del_eng
 If Not IsNull(adrsamcheader!t_tns_eng) Then tns_eng = adrsamcheader!t_tns_eng
 If Not IsNull(adrsamcheader!t_olsrno) Then olsrno = adrsamcheader!t_olsrno
 If Not IsNull(adrsamcheader!D_exprenenew) Then expect_rendt = adrsamcheader!D_exprenenew
 If Not IsNull(adrsamcheader!D_Propasal) Then propo_dt = adrsamcheader!D_Propasal
 If Not IsNull(adrsamcheader!t_accmgr) Then t_acctmgr = adrsamcheader!t_accmgr
 If Not IsNull(adrsamcheader!D_canceldate) Then d_cancel = adrsamcheader!D_canceldate
  If Not IsNull(adrsamcheader!t_nbtm) Then nbtm = adrsamcheader!t_nbtm
  If Not IsNull(adrsamcheader!credit_period) Then credit_str = adrsamcheader!credit_period
  
 If Not IsNull(adrsamcheader!csd_yesno) Then csd_str = adrsamcheader!csd_yesno
 
 If Not IsNull(adrsamcheader!d_oerecd_comm) Then dtrcd = adrsamcheader!d_oerecd_comm
If Not IsNull(adrsamcheader!t_cancel_rem) Then canres = adrsamcheader!t_cancel_rem
If Not IsNull(adrsamcheader!N_wct) Then wct = adrsamcheader!N_wct
If Not IsNull(adrsamcheader!t_backln) Then backline = adrsamcheader!t_backln
If Not IsNull(adrsamcheader!n_b2bvalue) Then b2b = adrsamcheader!n_b2bvalue

If Not IsNull(adrsamcheader!t_cont_persn) Then contnm = adrsamcheader!t_cont_persn
If Not IsNull(adrsamcheader!t_cont_mail) Then contemail = adrsamcheader!t_cont_mail
If Not IsNull(adrsamcheader!t_site_stock) Then sitestk = adrsamcheader!t_site_stock
If Not IsNull(adrsamcheader!t_Cont_No) Then contno = adrsamcheader!t_Cont_No
If Not IsNull(adrsamcheader!t_dummy_dt) Then dummy_dt = adrsamcheader!t_dummy_dt




If Not IsNull(adrsamcheader!n_base_cpy) Then base_cpy = adrsamcheader!n_base_cpy
If Not IsNull(adrsamcheader!t_mstg1) Then mstg1 = adrsamcheader!t_mstg1
If Not IsNull(adrsamcheader!n_mstg1_val) Then mstg1_val = adrsamcheader!n_mstg1_val
If Not IsNull(adrsamcheader!t_mstg2) Then mstg2 = adrsamcheader!t_mstg2
If Not IsNull(adrsamcheader!n_mstg2_val) Then mstg2_val = adrsamcheader!n_mstg2_val
If Not IsNull(adrsamcheader!t_mstg3) Then mstg3 = adrsamcheader!t_mstg3
If Not IsNull(adrsamcheader!n_mstg3_val) Then mstg3_val = adrsamcheader!n_mstg3_val
If Not IsNull(adrsamcheader!t_mstg4) Then mstg4 = adrsamcheader!t_mstg4
If Not IsNull(adrsamcheader!n_mstg4_val) Then mstg4_val = adrsamcheader!n_mstg4_val
If Not IsNull(adrsamcheader!t_mstg5) Then mstg5 = adrsamcheader!t_mstg5
If Not IsNull(adrsamcheader!n_mstg5_val) Then mstg5_val = adrsamcheader!n_mstg5_val
If Not IsNull(adrsamcheader!n_ats_per) Then ats_per = adrsamcheader!n_ats_per
If Not IsNull(adrsamcheader!n_wty_prd) Then wty_prd = adrsamcheader!n_wty_prd
If Not IsNull(adrsamcheader!d_tent_st_dt) Then tent_st_dt = adrsamcheader!d_tent_st_dt
If Not IsNull(adrsamcheader!d_go_live_dt) Then go_live_dt = adrsamcheader!d_go_live_dt
If Not IsNull(adrsamcheader!t_cur) Then cur = adrsamcheader!t_cur
If Not IsNull(adrsamcheader!t_div) Then divp = adrsamcheader!t_div


If Not IsNull(adrsamcheader!t_order_gp) Then Ordgp = adrsamcheader!t_order_gp
If Not IsNull(adrsamcheader!t_bid_cat) Then bidcat = adrsamcheader!t_bid_cat
If Not IsNull(adrsamcheader!t_prd_atchd) Then prodat = adrsamcheader!t_prd_atchd

't_nbtm N_wct
'expect_rendt = ""
'propo_dt = ""
't_acctmgr = ""
       strsql = " Delete From Tbl_Amc_Header_ho Where n_recordid =" & Val(txtAmcContractNumber.Tag) & ""
       Call doSqlDelete(strsql)
       
''       strsql = " Delete From Tbl_Amc_billing_ho Where n_recordid =" & Val(txtAmcContractNumber.Tag) & ""
''       Call doSqlDelete(strsql)
''
''       strsql = " Delete From tbl_Amc_LocBill_Ho Where n_recordid =" & Val(txtAmcContractNumber.Tag) & ""
''       Call doSqlDelete(strsql)
''
       strsql = " Delete From tbl_Amc_Sun Where n_recordid =" & Val(txtAmcContractNumber.Tag) & ""
       Call doSqlDelete(strsql)
''         End If
     Dim i  As Integer
     strsql = " Delete From tbl_deliverupd Where t_contractno ='" & txtAmcContractNumber & "'"
       Call doSqlDelete(strsql)
    For i = 1 To frmdeliverables.lstvwdelivarables.ListItems.count
If frmdeliverables.lstvwdelivarables.ListItems(i).Checked = True Then
'MsgBox lstvwdelivarables.ListItems(i)
'lstvwdelivarables.ListItems(i).SubItems(1)

       strsql = "insert into tbl_deliverupd(userid,t_contractno,Deliver_code) values('" & udtUserInfo.userId & "','" & txtAmcContractNumber & "','" & frmdeliverables.lstvwdelivarables.ListItems(i).SubItems(1) & "')"
       Call doSqlInsert(strsql)
       
       deliverbls = deliverbls & "," & frmdeliverables.lstvwdelivarables.ListItems(i).SubItems(2)
End If
Next
' 'Dim i  As Integer
'    Dim deliverbls As String
'    deliverbls = ""
'     strsql = " Delete From tbl_deliverupd Where t_contractno ='" & txtAmcContractNumber & "'"
'       Call doSqlDelete(strsql)
'    For i = 1 To frmdeliverables.lstvwdelivarables.ListItems.count
'If frmdeliverables.lstvwdelivarables.ListItems(i).Checked = True Then
''MsgBox lstvwdelivarables.ListItems(i)
''lstvwdelivarables.ListItems(i).SubItems(1)
'
'       strsql = "insert into tbl_deliverupd(t_contractno,Deliver_code) values('" & txtAmcContractNumber & "','" & frmdeliverables.lstvwdelivarables.ListItems(i).SubItems(1) & "')"
'       Call doSqlInsert(strsql)

       
'End If
'Next
If Len(deliverbls) > 0 Then
 deliverbls = Right(deliverbls, Len(deliverbls) - 1)
End If
  
  
'  amctype = adrsamcheader!t_amctype
'       conflag = adrsamcheader!t_conflag
'       billflag = adrsamcheader!t_billflag
'       spectrum = adrsamcheader!t_spectrum
'       brno = adrsamcheader!t_brno
'       cancelcode = adrsamcheader!t_cancel_reason_code
'       sysdate = adrsamcheader!d_sysdate
'       sun = adrsamcheader!t_sun
  
  'If adrsHeader("t_dummy_asst") <> "" Then cbo_dum = adrsHeader("t_dummy_asst")
  


' asst_bill = adrsamcheader!t_asst_bill
'end_cust_code = ""
'cust_branch = ""
'practices = ""
't_endcust_code,t_cust_branch,t_practices,
''" & end_cust_code & "','" & cust_branch & "','" & practices & "',
''t_practi_code
''t_verti_code
'practi_code = ""
'verti_code = ""
      ' oldformno = adrsamcheader!Old_format_contNo

    strsql = " Insert InTo Tbl_Amc_Header_ho ( userid, t_delmgr,t_delmgr_code,t_crmno,t_bkd_emp_code,t_Act_emp_code,n_islval,t_penalty_remarks,Old_format_contNo,t_practi_code,t_endcust_code,t_cust_branch,t_practices,t_asst_bill,d_dummy_asst_dt,t_dummy_dt,t_cont_persn,t_cont_mail,t_Cont_No,t_site_stock,t_dummy_asst,n_b2bvalue,t_backln,N_wct,t_Penalty,n_recordid,T_AMCContractNumber,D_AMCContractDate," & _
             " T_CustCode,T_AreaCode,T_DeptCode,T_CustName,T_AreaName,T_DeptName," & _
             " T_POReference,D_AMCStartDate," & _
             " D_AMCExpiryDate,N_AMCContractValue,N_AMCPeriod,N_BillType,T_SLAType," & _
             " T_PMFrequency,T_Conversiontype,T_Remarks,T_SLARemarks,T_response,T_resolution,D_updateddate, " & _
             " T_OlsrFlag,N_BillAmount,T_OriginatingAName,T_OriginatingAreaCode "
    If Trim(txtPOReference) <> "" Then strsql = strsql & ",D_PODate "
    strsql = strsql & ",T_sourceid ,T_year,T_deliverables,t_amctype,t_conflag,t_billflag,t_spectrum,t_brno,t_cancel_reason_code,d_sysdate,t_sun,t_oe,t_clari,backno,bookby,esdvalue,gsdvalue,gsdpercent,esdpercent,ins,N_Basecontractvalue,N_Taxvalue,T_taxtype,ren_remarks,oldcont,t_ker_per,t_tnn_per,t_ban_per,t_hyd_per,t_kol_per,t_pun_per,t_mum_per,t_guj_per,t_del_per,t_tns_per,t_ker_eng,t_tnn_eng,t_ban_eng,t_hyd_eng,t_kol_eng,t_pun_eng,t_mum_eng,t_guj_eng,t_del_eng,t_tns_eng,t_olsrno,d_oerecd,d_oeretnd,t_hocerem,t_adnlscope,D_exprenenew,D_Propasal,t_accmgr,d_canceldate,t_nbtm,d_oerecd_comm,credit_period,t_cancel_rem,csd_yesno,n_base_cpy,t_mstg1,n_mstg1_val,t_mstg2,n_mstg2_val,t_mstg3,n_mstg3_val,t_mstg4,n_mstg4_val,t_mstg5,n_mstg5_val,t_mstg6,n_mstg6_val,t_mstg7,n_mstg7_val,t_mstg8,n_mstg8_val,t_mstg9,n_mstg9_val,t_mstg10,n_mstg10_val,n_ats_per,n_wty_prd,d_tent_st_dt,d_go_live_dt,t_cur,t_div,t_order_gp,t_bid_cat,t_prd_atchd)  VALUES" & _
    "('" & udtUserInfo.userId & "','" & delmgr & "','" & delmgr_code & "','" & crm & "','" & bkd & "','" & act & "'," & islval & ",'" & txt_penalty & "','" & oldformno & "','" & practi_code & "','" & end_cust_code & "','" & cust_branch & "','" & practices & "','" & asst_bill & "'," & glblDateConnect & Format(dtpDummyexpdt, glblDateFormat) & glblDateConnect & ",'" & dummy_dt & "','" & contnm & "','" & contemail & "','" & contno & "','" & sitestk & "','" & cbo_dum & "'," & b2b & ",'" & backline & "'," & wct & ",'" & cbo_Penalty & "'," & txtAmcContractNumber.Tag & "," & _
             " '" & Trim(txtAmcContractNumber) & "'," & _
             " " & glblDateConnect & Format(dtpAmcDate, glblDateFormat) & glblDateConnect & " ," & _
             " '" & lblCustName.Tag & "','" & lblArea.Tag & "','" & lblDept.Tag & "', " & _
             " '" & txtCustomerName & "','" & txtDept & "','" & txtArea & "','" & txtPOReference & "'," & _
             " " & glblDateConnect & Format(dtpAmcStartDate, glblDateFormat) & glblDateConnect & " ," & _
             " " & glblDateConnect & Format(dtpAmcEndDate, glblDateFormat) & glblDateConnect & " ," & _
             " " & Val(txtContractValue) & "," & Val(txtNoOfMonths) & ",'" & Mid(txtPayMode, 1, 2) & "'," & _
             " '" & strSlaType & "','" & cboPmFrequency & "','" & strTypeFlag & "'," & _
             " '" & Trim(txtSpecialCommitment) & "','" & Trim(txtSlaRemarks) & "', " & _
             " '" & cboResponse & "','" & cboResolution & "'," & _
             " " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & ", " & _
             " '" & Mid(cboOLSR, 1, 1) & "'," & txtBillValue & " ,'" & txtOrgLoc & "'," & _
             " '" & lblOrgLoc.Tag & "'"
             
    If Trim(txtPOReference) <> "" Then strsql = strsql & " ," & glblDateConnect & Format(dtpPODate, glblDateFormat) & glblDateConnect & " "
    strsql = strsql & ",'" & udtsourceInfo.strSourceID & "','" & Year(glblServerDate) & "','" & deliverbls & "','" & amctype & "','" & conflag & "','" & billflag & "','" & spectrum & "','" & brno & "' ,'" & cancelcode & "',('" & sysdate & "'),'" & sun & "','" & cbo_oe & "','" & cbo_Clari & "','" & backlnNo & "','" & bkdby & "' ," & esd & "," & gsd & "," & gsdper & "," & esdper & ",'" & instl & "'," & baseval & "," & taxval & ",'" & taxtyp & "','" & renrem & "','" & contold & "','" & ker_per & "','" & tnn_per & "','" & ban_per & "','" & hyd_per & "','" & kol_per & "','" & pun_per & "','" & mum_per & "','" & guj_per & "','" & del_per & "','" & tns_per & "','" & ker_eng & "','" & tnn_eng & "','" & ban_eng & "','" & hyd_eng & "','" & kol_eng & "','" & pun_eng & "','" & mum_eng & "','" & guj_eng & "','" & del_eng & "','" & tns_eng & "','" & olsrno & "'," & glblDateConnect & Format(dtprecd, glblDateFormat) & glblDateConnect & "," & glblDateConnect & Format(dtpretnd, glblDateFormat) & glblDateConnect & " " & _
    ",'" & hocerem & "','" & txtadnlscope & "','" & expect_rendt & "','" & propo_dt & "','" & t_acctmgr & "','" & d_cancel & "','" & nbtm & "','" & dtrcd & "'," & credit_str & ",'" & canres & "','" & csd_str & "' ," & base_cpy & ",'" & mstg1 & "'," & mstg1_val & ",'" & mstg2 & "'," & mstg2_val & ",'" & mstg3 & "'," & mstg3_val & ",'" & mstg4 & "'," & mstg4_val & ",'" & mstg5 & "'," & mstg5_val & ",'" & mstg6 & "'," & mstg6_val & ",'" & mstg7 & "'," & mstg7_val & ",'" & mstg8 & "'," & mstg8_val & ",'" & mstg9 & "'," & mstg9_val & ",'" & mstg10 & "'," & mstg10_val & "," & ats_per & "," & wty_prd & "," & _
              " " & glblDateConnect & Format(tent_st_dt, glblDateFormat) & glblDateConnect & "," & glblDateConnect & Format(go_live_dt, glblDateFormat) & glblDateConnect & " , '" & cur & "', '" & divp & "', '" & Ordgp & "', '" & bidcat & "', '" & prodat & "')"
    
    'expect_rendt = ""
'propo_dt = ""
't_acctmgr = ""
    '  amctype = adrsamcheader!t_amctype
'       conflag = adrsamcheader!t_conflag
'       billflag = adrsamcheader!t_billflag
'       spectrum = adrsamcheader!t_spectrum
'       brno = adrsamcheader!t_brno
'       cancelcode = adrsamcheader!t_cancel_reason_code
'       sysdate = adrsamcheader!d_sysdate
'       sun = adrsamcheader!t_sun
    If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER
    
    
Dim areacode As String
Dim area As New ADODB.Recordset
Dim dtstart, dtend As String
    For iLoop = 1 To msfEntryDtl.Rows - 1
    dtstart = ""
    dtend = ""
    dtstart = msfEntryDtl.TextMatrix(iLoop, 40)
    dtend = msfEntryDtl.TextMatrix(iLoop, 41)
    'dtrpt = msfEntryDtl.TextMatrix(iLoop, 42)
    
    If dtstart = "" Then dtstart = Format(dtpAmcStartDate.Value, "yyyy-MM-dd")
    If dtend = "" Then dtend = Format(dtpAmcEndDate.Value, "yyyy-MM-dd")
      'If dtrpt = "" Then dtrpt = Format(dtpAmcEndDate.Value, "yyyy-MM-dd")

             strsql = "select  * from tbl_CustDept where T_DeptName = '" & msfEntryDtl.TextMatrix(iLoop, 12) & "' "
             Call doSqlSelect(strsql, adrsamcdept)
             
        If msfEntryDtl.TextMatrix(iLoop, 10) = msfEntryDtl.TextMatrix(iLoop, 12) Then strOlsrFlag = "1"
        If msfEntryDtl.TextMatrix(iLoop, 10) <> msfEntryDtl.TextMatrix(iLoop, 12) Then strOlsrFlag = "2"
            Dim amcamt As Double
             If Len(Trim(msfEntryDtl.TextMatrix(iLoop, 28))) > 0 Then
                  amcamt = msfEntryDtl.TextMatrix(iLoop, 28)
             Else
                  amcamt = 0
             End If
             areacode = ""
             area.Open "select t_sourceid from tbl_area where t_aname='" & msfEntryDtl.TextMatrix(iLoop, 12) & "'", adcnDb, adOpenKeyset
             If area.RecordCount > 0 Then
             areacode = area(0)
             End If
        strsql = " Insert InTo Tbl_Amc_Detail_Ho ( userid,N_AmcConfigSNo,n_recordid,N_Conversionrecordid," & _
             " N_ConfigSno,T_Conversiontype,T_Contracttype,T_Olsr,T_MachineModel," & _
             " T_Machinenumber,T_Configuration,T_OriginatingAName,T_OriginatingAreaCode,T_SupportingAName,T_SupportingAreaCode," & _
             " T_CustAddr,T_AreaCode,T_DeptCode,T_RenewalFlag,T_OlsrFlag,T_conflag,T_sourceid," & _
             " T_year,T_HostId,N_NoEngineer,T_SiteName,N_AMCValue,T_BillLocation," & _
             " T_BillLocationCode,T_Skillset,divi,d_amcexpirydate,d_amcstartdate,f_backline,t_oem_vendor,t_oem_refno,t_oem_helpline,d_enddate,t_resp,t_resl,t_slatype,chdflg,d_rptdate) VALUES  ('" & udtUserInfo.userId & "'," & iLoop & "," & _
             " " & txtAmcContractNumber.Tag & ", " & _
             " " & Val(msfEntryDtl.TextMatrix(iLoop, 1)) & ", " & _
             " " & Val(msfEntryDtl.TextMatrix(iLoop, 20)) & ", " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 3) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 4) & "', " & _
             " 'N', '" & msfEntryDtl.TextMatrix(iLoop, 29) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 9) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 8) & "', " & _
             " '" & txtOrgLoc & "', '" & lblOrgLoc.Tag & "'," & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 12) & "','" & areacode & "',  " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 13) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 18) & "', " & _
             " '" & adrsamcdept!T_DeptCode & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 14) & "','" & strOlsrFlag & "'," & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 43) & "','" & udtsourceInfo.strSourceID & "','" & Year(glblServerDate) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 22) & "' , " & Val(msfEntryDtl.TextMatrix(iLoop, 25)) & " , '" & msfEntryDtl.TextMatrix(iLoop, 26) & "' , " & amcamt & " ," & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 12) & "' , '" & msfEntryDtl.TextMatrix(iLoop, 10) & "' ," & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 27) & "','" & msfEntryDtl.TextMatrix(iLoop, 30) & "'," & glblDateConnect & Format(dtend, glblDateFormat) & glblDateConnect & " ," & glblDateConnect & Format(dtstart, glblDateFormat) & glblDateConnect & " , '" & Mid(msfEntryDtl.TextMatrix(iLoop, 31), 1, 1) & "','" & msfEntryDtl.TextMatrix(iLoop, 32) & "','" & msfEntryDtl.TextMatrix(iLoop, 33) & "','" & msfEntryDtl.TextMatrix(iLoop, 34) & "','" & msfEntryDtl.TextMatrix(iLoop, 35) & "','" & msfEntryDtl.TextMatrix(iLoop, 36) & "','" & msfEntryDtl.TextMatrix(iLoop, 37) & "','" & msfEntryDtl.TextMatrix(iLoop, 38) & "','" & msfEntryDtl.TextMatrix(iLoop, 39) & "'," & glblDateConnect & Format(msfEntryDtl.TextMatrix(iLoop, 42), glblDateFormat) & glblDateConnect & " )"
             
         area.Close
        If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER
        Dim str As String
        
        str = "update tbl_custarea set d_updateddate='" & Format(Now, glblDateFormat) & "' ,userid = '" & udtUserInfo.userId & "'  where t_areacode='" & msfEntryDtl.TextMatrix(iLoop, 18) & "'"
        Call doSqlUpdate(str)
        str = "update tbl_custdept set d_updateddate='" & Format(Now, glblDateFormat) & "' ,userid = '" & udtUserInfo.userId & "'  where t_deptcode='" & adrsamcdept!T_DeptCode & "'"
        Call doSqlUpdate(str)
        str = ""
        'In Case Of A2A Update Installation Table
        If msfEntryDtl.TextMatrix(iLoop, 3) = "S2S" Then
           strsql = " Update  Tbl_Amc_Detail_Ho Set T_conflag ='CON' ,T_year = '" & Year(glblServerDate) & "', " & _
                    " D_Condate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " " & _
                    " ,userid = '" & udtUserInfo.userId & "'" & _
                    " Where  n_recordid = " & Val(msfEntryDtl.TextMatrix(iLoop, 1)) & " AND " & _
                    " N_AmcConfigSNo = " & Val(msfEntryDtl.TextMatrix(iLoop, 19)) & " "
           Call doSqlUpdate(strsql)
           
           strsql = " Update  Tbl_Amc_Header_ho set D_updateddate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & "," & _
                    " T_year = '" & Year(glblServerDate) & "' " & _
                    " ,userid = '" & udtUserInfo.userId & "'" & _
                    " Where  " & _
                    " n_recordid = " & Val(msfEntryDtl.TextMatrix(iLoop, 1)) & ""
           Call doSqlUpdate(strsql)
           
        'In Case of W2S Update amc Table
        ElseIf msfEntryDtl.TextMatrix(iLoop, 3) = "W2S" Then
            strsql = " Update  Tbl_installation_OldConfiguration Set T_conflag ='CON' ,T_year = '" & Year(glblServerDate) & "', " & _
                     " D_condate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " " & _
                   " ,userid = '" & udtUserInfo.userId & "'" & _
                     " Where  n_recordid = " & Val(msfEntryDtl.TextMatrix(iLoop, 1)) & " AND " & _
                     " N_ICConfigNo = " & Val(msfEntryDtl.TextMatrix(iLoop, 19)) & " "
            Call doSqlUpdate(strsql)
            
            strsql = " Update  Tbl_installation set D_updateddate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & "," & _
                    " T_year = '" & Year(glblServerDate) & "' " & _
                    " ,userid = '" & udtUserInfo.userId & "'" & _
                    " Where  " & _
                    " n_recordid = " & Val(msfEntryDtl.TextMatrix(iLoop, 1)) & ""
            Call doSqlUpdate(strsql)
        
        End If
        Set adrsamcdept = Nothing
    Next iLoop
'    If adrsBill("T_BillLocName") <> "" Then txtBillSupLoc(iLoop) = adrsBill("T_BillLocName")
'           If adrsBill("T_BillLocCode") <> "" Then txtBillSupLoc(iLoop).Tag = adrsBill("T_BillLocCode")

'    If Trim(txtFrDate(0)) <> "" Then
'       For iLoop = 0 To txtBillSNo.count - 1
'           strsql = " Insert InTo Tbl_Amc_billing_ho (T_BillLocName,T_BillLocCode,N_BillingNo,n_recordid,D_From,D_To,D_DueDate," & _
'                 " N_Amount,T_sourceid, T_year) VALUES ('" & txtBillSupLoc(iLoop) & "','" & txtBillSupLoc(iLoop).Tag & "'," & txtBillSNo(iLoop) & "," & txtAmcContractNumber.Tag & ", " & _
'                 " " & glblDateConnect & Format(txtFrDate(iLoop), glblDateFormat) & glblDateConnect & " ," & _
'                 " " & glblDateConnect & Format(txtToDate(iLoop), glblDateFormat) & glblDateConnect & " ," & _
'                 " " & glblDateConnect & Format(txtPayDate(iLoop), glblDateFormat) & glblDateConnect & " ," & _
'                 " " & Val(txtAmount(iLoop)) & ",'" & udtsourceInfo.strSourceID & "','" & Year(glblServerDate) & "')"
'           If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER
'
'       Next iLoop
'    End If
'
'    If Trim(txtLoc(0)) <> "" Then
'       For iLoop = 0 To txtLoc.count - 1
'            strsql = " Insert InTo tbl_Amc_LocBill_Ho (n_recordid,n_srno,T_Location,T_LocCode," & _
'                 " N_BillAmt,T_BillLocation,T_BillLocationCode,T_sourceid,T_year) VALUES " & _
'                 " (" & txtAmcContractNumber.Tag & "," & txtLocNo(iLoop).Tag & ", " & _
'                 " '" & txtLoc(iLoop) & "', '" & txtLoc(iLoop).Tag & "'," & txtAmt(iLoop) & "," & _
'                 " '" & txtBillLoc(iLoop) & "','" & txtBillLoc(iLoop).Tag & "'," & _
'                 " '" & udtsourceInfo.strSourceID & "','" & Year(glblServerDate) & "')"
'
'            If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER
'       Next iLoop
'    End If
'

    If chk_assign.Value = 1 Then
    adcnDb.Execute "update tbl_amc_header_ho set chdfull='Yes'  ,userid = '" & udtUserInfo.userId & "' where t_amccontractnumber='" & Trim(txtAmcContractNumber) & "'"
    Else
    adcnDb.Execute "update tbl_amc_header_ho set chdfull='' ,userid = '" & udtUserInfo.userId & "' where t_amccontractnumber='" & Trim(txtAmcContractNumber) & "'"
    End If

    If msfSundtls.Rows > 1 Then
       For iLoop = 1 To msfSundtls.Rows - 1
           strsql = " Insert InTo tbl_Amc_Sun (userid,N_srno,N_AmcConfigSNo,n_recordid,T_ServiceType," & _
                    " D_AMCStartDate,D_AMCExpiryDate,N_AMCPeriod ,T_sourceid,T_year)" & _
                    " VALUES  ('" & udtUserInfo.userId & "'," & iLoop & "," & msfSundtls.TextMatrix(iLoop, 1) & ", " & _
                    " " & Val(txtAmcContractNumber.Tag) & ",'" & msfSundtls.TextMatrix(iLoop, 6) & "'," & _
                    " " & glblDateConnect & Format(msfSundtls.TextMatrix(iLoop, 7), glblDateFormat) & glblDateConnect & " ," & _
                    " " & glblDateConnect & Format(msfSundtls.TextMatrix(iLoop, 9), glblDateFormat) & glblDateConnect & " ," & _
                    " " & IIf(Len(msfSundtls.TextMatrix(iLoop, 8)) > 0, msfSundtls.TextMatrix(iLoop, 8), 0) & ",'" & _
                    " " & udtsourceInfo.strSourceID & "','" & Year(glblServerDate) & "') "
           If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER
       Next iLoop
    End If
    End If

    adcnDb.CommitTrans
    doDbInsert = True
    cbo_Clari.ListIndex = -1
    cbo_oe.ListIndex = -1
    cbo_Penalty.ListIndex = -1
    cbo_dum.ListIndex = 1
    Exit Function
    
ERR_HANDLER:
    adcnDb.RollbackTrans
    MsgBox Err.Description
    Call doMsgDisplay("ASSL2016")
    doDbInsert = False
End Function

Public Sub doLockme()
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

Private Sub cmdOkModify_Click()
    
    If getformValidate(Me, txtSupArea) = False Then Exit Sub
'    txtCustDept,
    If (cboProdDtlCat <> "") Then
       If getformValidate(Me, cboProdDtlCat, txtprdtyp, txtPrdMak, txtPrdMdl) = False Then Exit Sub
    End If
    If getformValidate(Me, cboAmcType) = False Then Exit Sub
    
    If (txtOrgLoc <> txtOrgLoc.Text And txtSupArea <> txtOrgLoc.Text) Then
       Call doMsgDisplay("ASSL9999", "Either Originating Location Or Supporting Location Should Be " & udtsourceInfo.strSourceName)
       If txtSupArea.Enabled = True Then txtSupArea.SetFocus
       Exit Sub
    End If
'     If cbo_backln1.ListIndex = 0 Then
''    If Len(txtmcno) = 0 Then
''    MsgBox ("Please Enter Machine Number")
''    txtmcno.SetFocus
''    Exit Sub
''    End If
'
'
''    If Len(txt_oemrefno1) = 0 Then
''    MsgBox ("Please Enter OEM/Vendor Ref.No")
''    txt_oemrefno1.SetFocus
''    Exit Sub
''    End If
''
''    If Len(txt_oemhelpline1) = 0 Then
''    MsgBox ("Please Enter OEM/Vendor Helpline No.")
''    txt_oemhelpline1.SetFocus
''    Exit Sub
''    End If
'    If Len(txt_oemvendor1) = 0 Then
'    MsgBox ("Please Select OEM/Vendor Name")
'     Call doSelMake(True, txt_oemvendor1)
'    Exit Sub
'    End If
'    If Len(txt_enddt) = 0 Then
'    MsgBox ("Please Enter EndDate.")
'    txt_enddt.SetFocus
'    Exit Sub
'    End If
'    End If
    
    
    If Len(Trim(cmb_resp1)) > 0 Then
       If Not IsNumeric(cmb_resp1) Then
           MsgBox "Please Enter Numeric Data in Response"
           cmb_resp1.SetFocus
           Exit Sub
        End If
     End If
     If Len(Trim(cmb_resl1)) > 0 Then
       If Not IsNumeric(cmb_resl1) Then
           MsgBox "Please Enter Numeric Data in Resolution"
           cmb_resl1.SetFocus
            Exit Sub
        End If
     End If
     
     'in Resolution in Response
      If Not IsNumeric(txtNoEngineers) Then
         MsgBox "Please Enter Numeric Data in Quantity "
         txtNoEngineers.SetFocus
          Exit Sub
        End If
   
'     If Option3.Enabled = True And Option4.Enabled = True Then
'     If Option3 = False And Option4 = False Then
'     MsgBox "please select the option ESD or GSD"
'      Exit Sub
'     End If
'      ElseIf Option3.Enabled = True Then
'      MsgBox "please select the option ESD"
'       Exit Sub
'      ElseIf Option4.Enabled = True Then
'      MsgBox "please select the option GSD"
'       Exit Sub
'     End If

If Trim(txtmcno.Text) <> "" Then
If Trim(txtmcno.Text) <> "NA" And Trim(txtmcno.Text) <> "na" Then
    Dim rsdupli As New ADODB.Recordset
   Dim rsdupli1 As New ADODB.Recordset
   'rsdupli.Open "select count(*) from tbl_amc_detail_ho where t_machinenumber='" & txtmcno.Text & "' and n_recordid<>" & txtAmcContractNumber.Tag & " and n_amcconfigsno<>" & msfEntryDtl.TextMatrix(msfEntryDtl.row, 0) & " and d_amcexpirydate>='" & Format(Now, "yyyy-MM-dd") & "'", adcnDb, adOpenKeyset
    rsdupli.Open "select count(*) from tbl_amc_detail_ho where t_machinenumber='" & txtmcno.Text & "' and n_recordid<>" & txtAmcContractNumber.Tag & " and d_amcexpirydate>='" & Format(Now, "yyyy-MM-dd") & "'", adcnDb, adOpenKeyset

   rsdupli1.Open "select b.t_amccontractnumber from tbl_amc_detail_ho a,tbl_amc_header_ho b where a.t_machinenumber='" & txtmcno.Text & "' and a.n_recordid<>" & txtAmcContractNumber.Tag & " and a.n_amcconfigsno<>" & msfEntryDtl.TextMatrix(msfEntryDtl.row, 0) & " and a.n_recordid=b.n_recordid and a.d_amcexpirydate>='" & Format(Now, "yyyy-MM-dd") & "' order by t_amccontractnumber", adcnDb, adOpenKeyset
   
Dim strmach, amccon As String
amccon = ""
strmach = ""
Do While Not rsdupli1.EOF = True
If amccon <> rsdupli1(0).Value Then
amccon = rsdupli1(0).Value
strmach = strmach & rsdupli1(0).Value & ","
End If
rsdupli1.MoveNext
Loop
  rsdupli1.Close
  
   If Mid(StrReverse(strmach), 1, 1) = "," Then
   strmach = StrReverse(Mid(StrReverse(strmach), 2, Len(strmach)))
   End If
   
   If rsdupli(0) > 0 Then
   MsgBox "Machine Number Already Exist For " & strmach, vbInformation, "HOCSMS"
   txtmcno.SetFocus
   Exit Sub
   End If
   rsdupli.Close
   
   Dim checkdup As String
    Dim intg, j, i As Integer
    checkdup = ""
    intg = 0
    'For i = 1 To msfEntryDtl.Rows - 1
    If Trim(txtmcno.Text) <> "" Then
    For j = 1 To msfEntryDtl.Rows - 1
    If txtmcno.Text = Trim(msfEntryDtl.TextMatrix(j, 9)) And msfEntryDtl.TextMatrix(j, 0) <> msfEntryDtl.TextMatrix(msfEntryDtl.row, 0) Then
        intg = intg + 1
    End If
    Next j
    If intg >= 1 Then
    MsgBox txtmcno.Text & " Is Duplicated!"
    Exit Sub
    End If
    intg = 0
    End If
    'Next i

   
  End If
  End If
    Call doModifyFlex
   'Call doUnlockfrm(Me)
    fraModify.Visible = False
    SSTAmc.Enabled = True
End Sub

Private Sub cmdsubmit_Click()

    If getformValidate(Me, txtCustomerName, txtOrgLoc, txtPayMode, txtContractValue, cboOLSR, txtBillValue, txtNoOfMonths) = False Then
       SSTAmc.Tab = 0
       Exit Sub
    End If
    
    If getformValidate(Me, txtSupLoc) = False Then Exit Sub
    'txtCustDept,
    If (cboProgCat <> "") Then
       If getformValidate(Me, cboProgCat, txtPrdType, txtPrdMake, txtPrdModel) = False Then Exit Sub
    End If
    If getformValidate(Me, cboAmc) = False Then Exit Sub
           
    If (txtOrgLoc <> txtOrgLoc.Text And txtSupLoc <> txtOrgLoc.Text) Then
       Call doMsgDisplay("ASSL9999", "Either Originating Location Or Supporting Location Should Be " & txtOrgLoc.Text)
       If txtSupLoc.Enabled = True Then txtSupLoc.SetFocus
       Exit Sub
    End If
    
    If txtOrgLoc = udtsourceInfo.strSourceName Then
'       If Val(txtContractValue) < Val(txtQty) * Val(txtAmcValue) Then
'          Call doMsgDisplay("ASSL2021", "Total Amount ", " Contract Value")
'          If txtAmcValue.Enabled = True Then txtAmcValue.SetFocus
'          Exit Sub
'       End If
'    Else
'       If Val(txtBillValue) < Val(txtQty) * Val(txtAmcValue) Then
'          Call doMsgDisplay("ASSL2021", "Total Amount ", " Billing Amount")
'          If txtAmcValue.Enabled = True Then txtAmcValue.SetFocus
'          Exit Sub
'       End If
    End If
'    If cbo_backln.ListIndex = 0 Then
''    If Len(txtMacNo) = 0 Then
''    MsgBox ("Please Enter Machine Number")
''    txtMacNo.SetFocus
''    Exit Sub
''    End If
'
'    If Len(txt_oemvendor) = 0 Then
'    MsgBox ("Please Select OEM/VendorName")
'   Call doSelMake(True, txt_oemvendor)
'    Exit Sub
'    End If
'
''    If Len(txt_oemrefno) = 0 Then
''    MsgBox ("Please Enter OEM/Vendor Ref.No.")
''    txt_oemrefno.SetFocus
''    Exit Sub
''    End If
''
''    If Len(txt_oemhelpline) = 0 Then
''    MsgBox ("Please Enter OEM/Vendor Helpline.No.")
''    txt_oemhelpline.SetFocus
''    Exit Sub
''    End If
'
'     If Len(txt_enddt1) = 0 Then
'    MsgBox ("Please Enter EndDate")
'    txt_enddt1.SetFocus
'    Exit Sub
'    End If
'
'    End If
    If Len(Trim(cmb_resp)) > 0 Then
       If Not IsNumeric(cmb_resp) Then
           MsgBox "Please Enter Numeric Data in Response"
           cmb_resp.SetFocus
           Exit Sub
        End If
     End If
     If Len(Trim(cmb_resl)) > 0 Then
       If Not IsNumeric(cmb_resl) Then
           MsgBox "Please Enter Numeric Data in Resolution"
           cmb_resl.SetFocus
            Exit Sub
        End If
     End If
     ' in Response in Resolution
      If Not IsNumeric(txtNoEng) Then
         MsgBox "Please Enter Numeric Data in Quantity "
         txtNoEng.SetFocus
          Exit Sub
        End If
   
   If Trim(txtMacNo.Text) <> "" Then
If Trim(txtMacNo.Text) <> "NA" And Trim(txtMacNo.Text) <> "na" Then
   
   Dim rsdupli As New ADODB.Recordset
   Dim rsdupli1 As New ADODB.Recordset
   rsdupli.Open "select count(*) from tbl_amc_detail_ho where t_machinenumber='" & txtMacNo.Text & "' and d_amcexpirydate>='" & Format(Now, "yyyy-MM-dd") & "'", adcnDb, adOpenKeyset
   rsdupli1.Open "select b.t_amccontractnumber from tbl_amc_detail_ho a,tbl_amc_header_ho b where a.t_machinenumber='" & txtMacNo.Text & "' and a.n_recordid=b.n_recordid and a.d_amcexpirydate>='" & Format(Now, "yyyy-MM-dd") & "' order by t_amccontractnumber", adcnDb, adOpenKeyset
   
Dim strmach, amccon As String
amccon = ""
strmach = ""
Do While Not rsdupli1.EOF = True
If amccon <> rsdupli1(0).Value Then
amccon = rsdupli1(0).Value
strmach = strmach & rsdupli1(0).Value & ","
End If
rsdupli1.MoveNext
Loop
  rsdupli1.Close
  
   If Mid(StrReverse(strmach), 1, 1) = "," Then
   strmach = StrReverse(Mid(StrReverse(strmach), 2, Len(strmach)))
   End If
   
   If rsdupli(0) > 0 Then
   MsgBox "Machine Number Already Exist For " & strmach, vbInformation, "HOCSMS"
   txtMacNo.SetFocus
   Exit Sub
   End If
   rsdupli.Close
   
   
   Dim i As Integer
Dim checkdup As String
    Dim intg, j As Integer
    checkdup = ""
    intg = 0
    'For i = 1 To msfEntryDtl.Rows - 1
    If Trim(txtMacNo.Text) <> "" Then
    For j = 1 To msfEntryDtl.Rows - 1
    If txtMacNo.Text = Trim(msfEntryDtl.TextMatrix(j, 9)) Then
        intg = intg + 1
    End If
    Next j
    If intg >= 1 Then
    MsgBox txtMacNo.Text & " Is Already Entered!"
    Exit Sub
    End If
    intg = 0
    End If
    'Next i
    
    

End If
End If



'     If Option1.Enabled = True And Option2.Enabled = True Then
'     If Option1 = False And Option2 = False Then
'     MsgBox "please select the option ESD or GSD"
'      Exit Sub
'     End If
'      ElseIf Option1.Enabled = True Then
'      MsgBox "please select the option ESD"
'       Exit Sub
'      ElseIf Option2.Enabled = True Then
'      MsgBox "please select the option GSD"
'       Exit Sub
'     End If

    Call doAddFlexGrid
'    If UCase(Trim(txtPrdMake)) = "SUN" Then Call doAssignSun
    Call doCleartext
    cmb_sla.ListIndex = cboSlaType.ListIndex
'    If cboSlaType.ListIndex = 0 Then
'     cmb_sla.ListIndex = 0
'    ElseIf cboSlaType.ListIndex = 1 Then
'    cmb_sla.ListIndex = 1
'    End If
  
    
    
End Sub

'Private Sub doAssignSun()
'Dim introw As Integer
'Dim intMax As Integer
'Dim iLoop As Integer
'
'introw = msfSundtls.Rows
'intMax = introw + Val(txtQty)
'
'With msfSundtls
'     For iLoop = introw To intMax - 1
'        .Rows = .Rows + 1
''        .TextMatrix(iLoop, 1) = intSrNo ' Sr No Corr First Dtls
'        .TextMatrix(iLoop, 2) = iLoop
'        .TextMatrix(iLoop, 3) = txtPrdModel    ' Model
''        .TextMatrix(iLoop, 4) = txtMachineNo         ' M/C No
''        .TextMatrix(iLoop, 5) = txtHostId       ' Host Id
'        .TextMatrix(iLoop, 6) = txtServiceType ' Service Type
'        .TextMatrix(iLoop, 7) = Format(dtpAmcStartDate, glblDateFormat) ' Con St Date
'        .TextMatrix(iLoop, 8) = txtNoOfMonths ' No Of Months
'        .TextMatrix(iLoop, 9) = Format(dtpAmcEndDate) ' Con End Date
'     Next iLoop
'End With
'
'End Sub


Private Function doCleartext()
    cboAmc.ListIndex = -1
    cboProgCat.ListIndex = -1
'    cbo_Clari.ListIndex = -1
'    cbo_oe.ListIndex = -1
    txtPrdType = ""
    txtPrdMake = ""
    txtPrdModel = ""
    txtConfiguration = ""
'    txtOrgLoc = ""
'    txtSupLoc = ""
'    txtAddress = ""
'    txtCustArea = ""
'    txtCustDept = ""
   ' txtQty = ""
'    lblCustArea.Tag = ""
'    lblCustDept.Tag = ""
    
    '''''''''''''''''
'    txtBillingLocation = ""
'    lblBillLoc.Tag = ""
    txtNoEng = ""
   ' txtSitName = ""
    txtMacNo = ""
   ' txtSkill = ""
    txtAmcValue = ""
    lblModel2.Tag = ""
'    Option1.Value = False
'    Option2.Value = False
    cbo_backln.ListIndex = 1
    cmb_resp = ""
    cmb_resl = ""
    'cmb_sla.ListIndex = -1
Label18(0).Visible = False
txt_oemvendor = ""
txt_oemvendor.Visible = False
txt_oemrefno = ""
txt_oemrefno.Visible = False
txt_oemhelpline = ""
txt_oemhelpline.Visible = False
imgHelpOEMvend.Visible = False
chk_multiline.Value = 0
drp_chd.ListIndex = 0
drp_chd1.ListIndex = 0
drp_chd2.ListIndex = 0
End Function

Private Function doAddFlexGrid()
Dim strTypeFlag As String
Dim strRenFlag As String
Dim iLoop As Integer
Dim introw As Integer
Dim intMax As Integer
Dim strdtlslatype As String

If optNew = True Then
   strTypeFlag = "New"
   strRenFlag = "N"
ElseIf optW2A = True Then
   strTypeFlag = "W2S"
   strRenFlag = "R"
ElseIf optA2A = True Then
   strTypeFlag = "S2S"
   strRenFlag = "R"
End If
If cmb_sla.ListIndex = 0 Then strdtlslatype = "N"
If cmb_sla.ListIndex = 1 Then strdtlslatype = "S"
If cmb_sla.ListIndex = 2 Then strdtlslatype = "M"
If cmb_sla.ListIndex = 3 Then strdtlslatype = "O"
If cmb_sla.ListIndex = 4 Then strdtlslatype = "P"
If cmb_sla.ListIndex = -1 Then strdtlslatype = ""
introw = msfEntryDtl.Rows
If chk_multiline.Value = 1 Then
intMax = introw + Val(txtNoEng) - 1
ElseIf chk_multiline.Value = 0 Then
intMax = introw
End If
For iLoop = introw To intMax
   
    With msfEntryDtl
         .Rows = msfEntryDtl.Rows + 1
         If iLoop > 1 Then
            .TextMatrix(iLoop, 0) = Val(.TextMatrix(iLoop - 1, 0)) + 1
'            If UCase(Trim(txtPrdMake)) = "SUN" Then msfSundtls.TextMatrix(iLoop, 1) = .TextMatrix(iLoop, 0) = Val(.TextMatrix(iLoop - 1, 0)) + 1
         Else
            .TextMatrix(iLoop, 0) = iLoop
'            If UCase(Trim(txtPrdMake)) = "SUN" Then msfSundtls.TextMatrix(iLoop, 1) = iLoop
         End If
         
         .TextMatrix(iLoop, 1) = "" ' Config no( Conversion No)
         .TextMatrix(iLoop, 2) = ""
         
         .TextMatrix(iLoop, 3) = strTypeFlag
         .TextMatrix(iLoop, 4) = cboAmc
         
         .TextMatrix(iLoop, 5) = txtPrdType
         .TextMatrix(iLoop, 6) = txtPrdMake
         .TextMatrix(iLoop, 7) = txtPrdModel
         .TextMatrix(iLoop, 8) = txtConfiguration
         .TextMatrix(iLoop, 9) = txtMacNo
         
         .TextMatrix(iLoop, 10) = lblSupLoc.Tag
         '.TextMatrix(iLoop, 11) = txtNoEng
         If chk_multiline.Value = 1 Then
         .TextMatrix(iLoop, 11) = 1
         Else
         .TextMatrix(iLoop, 11) = txtNoEng          'NoEngtxtAddress
         End If
         .TextMatrix(iLoop, 12) = txtSupLoc
         .TextMatrix(iLoop, 13) = txtcustaddr
         .TextMatrix(iLoop, 14) = strRenFlag
         .TextMatrix(iLoop, 15) = txtCustArea
         .TextMatrix(iLoop, 16) = txtCustDept
         .TextMatrix(iLoop, 17) = cboProgCat
         .TextMatrix(iLoop, 18) = lblCustArea.Tag
         .TextMatrix(iLoop, 19) = lblCustDept.Tag
         .TextMatrix(iLoop, 20) = ""  'Con SrNo
         ''''''''''''''''''''''''''''''''''''''''
        ' .TextMatrix(iLoop, 23) = txtBillingLocation 'BillLoc
         .TextMatrix(iLoop, 24) = lblBillLoc.Tag    'BillLoc Code
         If chk_multiline.Value = 1 Then
         .TextMatrix(iLoop, 25) = 1
         Else
         .TextMatrix(iLoop, 25) = txtNoEng          'NoEng
         End If
         .TextMatrix(iLoop, 26) = ""       'Site Name
         '.TextMatrix(iLoop, 27) = txtSkill          'SkillSet
         .TextMatrix(iLoop, 28) = txtAmcValue       'AMC VALUE
         .TextMatrix(iLoop, 29) = lblModel1.Tag        '
         If Option1.Value = True Then
         .TextMatrix(iLoop, 30) = "GSD"
         ElseIf Option2.Value = True Then
         .TextMatrix(iLoop, 30) = "ESD"
         End If
         .TextMatrix(iLoop, 31) = cbo_backln
         .TextMatrix(iLoop, 32) = txt_oemvendor
         .TextMatrix(iLoop, 33) = txt_oemrefno
         .TextMatrix(iLoop, 34) = txt_oemhelpline
          .TextMatrix(iLoop, 35) = txt_enddt1
          .TextMatrix(iLoop, 36) = cmb_resp
          .TextMatrix(iLoop, 37) = cmb_resl
          .TextMatrix(iLoop, 38) = strdtlslatype
          .TextMatrix(iLoop, 39) = drp_chd.Text
           .TextMatrix(iLoop, 43) = "N"
'           If chk_multiline.Value = 1 Then
'         .Rows = .Rows + 1
'          End If
         .row = iLoop
         .Col = 2
'         Set msfEntryDtl.CellPicture = LoadPicture(App.Path & "\PIC\Help.bmp")
         Set msfEntryDtl.CellPicture = mdifrmCSMS.imlClaspAction.ListImages("HelpDtl").Picture
    End With
Next iLoop

End Function

Private Function doAssignDtls()
Dim iLoop As Integer

    With msfEntryDtl
         iLoop = .row
         If Trim(.TextMatrix(iLoop, 4)) <> "" Then cboAmcType = .TextMatrix(iLoop, 4)
         If Trim(.TextMatrix(iLoop, 17)) <> "" Then cboProdDtlCat = .TextMatrix(iLoop, 17)
         
         txtprdtyp = .TextMatrix(iLoop, 5)
         txtPrdMak = .TextMatrix(iLoop, 6)
         txtPrdMdl = .TextMatrix(iLoop, 7)
         txtConfig = .TextMatrix(iLoop, 8)
         txtmcno = .TextMatrix(iLoop, 9)
         
'        txtorgArea = .TextMatrix(iLoop, 10)
         txtSupArea = .TextMatrix(iLoop, 12)
         txtCustAdd = .TextMatrix(iLoop, 13)
         txtCstArea = .TextMatrix(iLoop, 15)
         txtCstDept = .TextMatrix(iLoop, 16)
         lblCstArea.Tag = .TextMatrix(iLoop, 18)
         lblCstDept.Tag = .TextMatrix(iLoop, 19)
         
         '''''''''''''''''''''''''''''''''''''
         txtBillingArea = .TextMatrix(iLoop, 23)
         lblBillingArea.Tag = .TextMatrix(iLoop, 24)
         txtNoEngineers = .TextMatrix(iLoop, 25)
         'txtSiteName = .TextMatrix(iLoop, 26)
'         txtmcno = .TextMatrix(iLoop, 26)
        ' txtSkillSet = .TextMatrix(iLoop, 27)
         txtAMCVal = .TextMatrix(iLoop, 28)
         lblModel2.Tag = .TextMatrix(iLoop, 29)
         If .TextMatrix(iLoop, 30) = "GSD" Then
         Option3.Value = True
         Option4.Value = False
         ElseIf .TextMatrix(iLoop, 30) = "ESD" Then
         Option4.Value = True
         Option3.Value = False
         End If
     If .TextMatrix(iLoop, 31) = "Yes" Then
      Label18(1).Visible = True
      txt_oemvendor1.Visible = True
      txt_oemrefno1.Visible = True
       txt_oemhelpline1.Visible = True
      imgHelpOEMvend1.Visible = True
     'cbo_backln1 = .TextMatrix(iLoop, 31)
     cbo_backln1.ListIndex = 0
     txt_oemvendor1 = .TextMatrix(iLoop, 32)
     txt_oemrefno1 = .TextMatrix(iLoop, 33)
     txt_oemhelpline1 = .TextMatrix(iLoop, 34)
     txt_enddt = .TextMatrix(iLoop, 35)
     ElseIf .TextMatrix(iLoop, 31) = "No" Then
     'cbo_backln1 = .TextMatrix(iLoop, 31)
     cbo_backln1.ListIndex = 1
     Label18(1).Visible = False
      txt_oemvendor1.Visible = False
      txt_oemrefno1.Visible = False
       txt_oemhelpline1.Visible = False
    imgHelpOEMvend1.Visible = False
     End If
     If .TextMatrix(iLoop, 36) <> "" Then
     cmb_resp1 = .TextMatrix(iLoop, 36)
     Else
     cmb_resp1 = ""
     End If
     If .TextMatrix(iLoop, 37) <> "" Then
     cmb_resl1 = .TextMatrix(iLoop, 37)
     Else
     cmb_resl1 = ""
     
     End If
     'If cmb_sla.ListIndex = 0 Then strdtlslatype = "N"
''If cmb_sla.ListIndex = 1 Then strdtlslatype = "S"
'If cmb_sla.ListIndex = -1 Then strdtlslatype = ""
     ' Call doUserListadd(cboSlaType, "Std Agreement", "24X7 Agreement")
     If .TextMatrix(iLoop, 38) = "N" Then
     cmb_sla1 = "9X6"
     ElseIf .TextMatrix(iLoop, 38) = "S" Then
     cmb_sla1 = "24X7"
     ElseIf .TextMatrix(iLoop, 38) = "M" Then
     cmb_sla1 = "8X5"
     
     ElseIf .TextMatrix(iLoop, 38) = "O" Then
     cmb_sla1 = "8X6"
     ElseIf .TextMatrix(iLoop, 38) = "P" Then
     cmb_sla1 = "9X5"
     Else
     cmb_sla1.ListIndex = -1
     End If
     If Trim(.TextMatrix(iLoop, 39)) <> "" Then drp_chd1.Text = .TextMatrix(iLoop, 39) Else drp_chd1.ListIndex = 0
     
    End With
   ' Call do4fms
End Function

Private Function doModifyFlex()
Dim iLoop As Integer

    With msfEntryDtl
         iLoop = .row
         .TextMatrix(iLoop, 4) = cboAmcType
         .TextMatrix(iLoop, 5) = txtprdtyp
         .TextMatrix(iLoop, 6) = txtPrdMak
         .TextMatrix(iLoop, 7) = txtPrdMdl
         .TextMatrix(iLoop, 8) = txtConfig
         .TextMatrix(iLoop, 9) = txtmcno
         
        .TextMatrix(iLoop, 10) = lblSupLoc.Tag
         .TextMatrix(iLoop, 11) = txtNoEngineers
         .TextMatrix(iLoop, 12) = txtSupArea
         .TextMatrix(iLoop, 13) = txtCustAdd
         .TextMatrix(iLoop, 15) = txtCstArea
         .TextMatrix(iLoop, 16) = txtCstDept
         .TextMatrix(iLoop, 17) = cboProdDtlCat
         
         .TextMatrix(iLoop, 18) = lblCstArea.Tag
         .TextMatrix(iLoop, 19) = lblCstDept.Tag
         
         '''''''''''''''''''''''''''''''''''''''
         .TextMatrix(iLoop, 23) = txtBillingArea        'BillLoc
         .TextMatrix(iLoop, 24) = lblBillingArea.Tag    'BillLoc Code
         .TextMatrix(iLoop, 25) = txtNoEngineers        'NoEng
         '.TextMatrix(iLoop, 26) = txtSiteName           'Site Name
         '.TextMatrix(iLoop, 27) = txtSkillSet           'SkillSet
         .TextMatrix(iLoop, 28) = txtAMCVal             'AMC Value
         .TextMatrix(iLoop, 29) = lblModel2.Tag
         If Option3.Value = True Then
         .TextMatrix(iLoop, 30) = "GSD"
         ElseIf Option4.Value = True Then
         .TextMatrix(iLoop, 30) = "ESD"
         End If
         .TextMatrix(iLoop, 31) = cbo_backln1
         .TextMatrix(iLoop, 32) = txt_oemvendor1
         .TextMatrix(iLoop, 33) = txt_oemrefno1
         .TextMatrix(iLoop, 34) = txt_oemhelpline1
         .TextMatrix(iLoop, 35) = txt_enddt
         .TextMatrix(iLoop, 36) = cmb_resp1
         .TextMatrix(iLoop, 37) = cmb_resl1
         Dim strdtlslatype As String
         If cmb_sla1.ListIndex = 0 Then strdtlslatype = "N"
         If cmb_sla1.ListIndex = 1 Then strdtlslatype = "S"
         If cmb_sla1.ListIndex = 2 Then strdtlslatype = "M"
         If cmb_sla1.ListIndex = 3 Then strdtlslatype = "O"
         If cmb_sla1.ListIndex = 4 Then strdtlslatype = "P"
         If cmb_sla1.ListIndex = -1 Then strdtlslatype = ""
         .TextMatrix(iLoop, 38) = strdtlslatype
         .TextMatrix(iLoop, 39) = drp_chd1.Text
         Option3.Value = False
          Option4.Value = False
    End With
End Function

Private Sub cmdSunCancel_Click()
    Call doRemoveSunCntrl
    Call doUnlockfrm(Me)
    fraSun.Visible = False
    SSTAmc.Enabled = True
   
End Sub

Private Sub cmdSunOk_Click()
Dim iLoop As Integer
Dim intMonth As Integer
    
    intMonth = 0
    
    If getformValidate(Me, txtSuppArea, cboAMCTyp) = False Then Exit Sub
    'txtCustDept,
    If Trim(txtProdCat) <> "" Then
       If getformValidate(Me, txtPrdtType, txtPrdtMake, txtPrdtModel) = False Then Exit Sub
    End If
    
'    For iLoop = 0 To txtsunmonths.count - 1
'        If Val(txtsunmonths(iLoop)) = 0 Then
'           Call doMsgDisplay("ASSL2025", "No Of Months")
'           If txtsunmonths(iLoop).Enabled = True Then txtsunmonths(iLoop).SetFocus
'           Exit Sub
'        ElseIf Trim(txtServType(iLoop)) = "" Then
'           Call doMsgDisplay("ASSL2025", "Service Type")
'           If txtServType(iLoop).Enabled = True Then txtServType(iLoop).SetFocus
'           Exit Sub
'        Else
'           intMonth = intMonth + Val(txtsunmonths(iLoop))
'        End If
'    Next iLoop
'    If intMonth < Val(txtNoOfMonths) Then
'       Call doMsgDisplay("ASSL9999", "Total Warranty Period Should Be Equal To " & Val(txtNoOfMonths))
'       If txtsunmonths(txtSunSrNo.count - 1).Enabled = True Then txtsunmonths(txtSunSrNo.count - 1).SetFocus
'       Exit Sub
'    End If
'     If cbo_backln2.ListIndex = 0 Then
'    If Len(txtMachineNo) = 0 And txtProdCat <> "Software" Then
'    MsgBox ("Please Enter Machine Number")
'    txtMachineNo.SetFocus
'    Exit Sub
'    End If
'
'
'    If Len(txt_oemvendor2) = 0 Then
'    MsgBox ("Please Select OEM/Vendor Name")
'    Call doSelMake(True, txt_oemvendor2)
'    Exit Sub
'    End If
'
''    If Len(txt_oemrefno2) = 0 Then
''     MsgBox ("Please Enter OEM/Vendor Ref No.")
''     txt_oemrefno2.SetFocus
''    Exit Sub
''    End If
''    If Len(txt_oemhelpline2) = 0 Then
''     MsgBox ("Please Enter OEM/Vendor Helpline No.")
''       txt_oemhelpline2.SetFocus
''    Exit Sub
''    End If
'    If Len(txt_enddt2) = 0 Then
'     MsgBox ("Please Enter End date")
'       txt_enddt2.SetFocus
'    Exit Sub
'    End If
'    End If
    
    If Trim(qty) = "" Then
    MsgBox "Please Enter Quantity!", vbCritical, "HOCSMS"
    qty.SetFocus
    Exit Sub
    End If
    
    If IsNumeric(Trim(qty.Text)) = True Then
    Else
    MsgBox "Quantity Should Be Numeric!", vbCritical, "HOCSMS"
    qty.SetFocus
    Exit Sub
    End If
    If Len(Trim(cmb_resp2)) > 0 Then
       If Not IsNumeric(cmb_resp2) Then
           MsgBox "Please Enter Numeric Data in Response"
           cmb_resp2.SetFocus
           Exit Sub
        End If
     End If
     If Len(Trim(cmb_resl2)) > 0 Then
       If Not IsNumeric(cmb_resl2) Then
           MsgBox "Please Enter Numeric Data in Resolution"
           cmb_resl2.SetFocus
            Exit Sub
        End If
     End If
     '
      If Not IsNumeric(qty) Then
         MsgBox "Please Enter Numeric Data in Quantity "
         qty.SetFocus
          Exit Sub
        End If
   
   If Trim(txtMachineNo.Text) <> "" Then
  If txtMachineNo.Text <> "NA" And txtMachineNo.Text <> "na" Then
    
    Dim rsdupli As New ADODB.Recordset
   Dim rsdupli1 As New ADODB.Recordset
     'rsdupli.Open "select count(*) from tbl_amc_detail_ho where t_machinenumber='" & txtMachineNo.Text & "' and n_recordid<>" & txtAmcContractNumber.Tag & " and n_amcconfigsno<>" & msfEntryDtl.TextMatrix(msfEntryDtl.row, 0) & " and d_amcexpirydate>='" & Format(Now, "yyyy-MM-dd") & "'", adcnDb, adOpenKeyset
   rsdupli.Open "select count(*) from tbl_amc_detail_ho where t_machinenumber='" & txtMachineNo.Text & "' and n_recordid<>" & txtAmcContractNumber.Tag & "  and d_amcexpirydate>='" & Format(Now, "yyyy-MM-dd") & "'", adcnDb, adOpenKeyset
   rsdupli1.Open "select b.t_amccontractnumber from tbl_amc_detail_ho a,tbl_amc_header_ho b where a.t_machinenumber='" & txtMachineNo.Text & "' and a.n_recordid<>" & txtAmcContractNumber.Tag & " and a.n_amcconfigsno<>" & msfEntryDtl.TextMatrix(msfEntryDtl.row, 0) & " and a.n_recordid=b.n_recordid and a.d_amcexpirydate>='" & Format(Now, "yyyy-MM-dd") & "' order by t_amccontractnumber", adcnDb, adOpenKeyset
   
Dim strmach, amccon As String
amccon = ""
strmach = ""
Do While Not rsdupli1.EOF = True
If amccon <> rsdupli1(0).Value Then
amccon = rsdupli1(0).Value
strmach = strmach & rsdupli1(0).Value & ","
End If
rsdupli1.MoveNext
Loop
  rsdupli1.Close
  
   If Mid(StrReverse(strmach), 1, 1) = "," Then
   strmach = StrReverse(Mid(StrReverse(strmach), 2, Len(strmach)))
   End If
   
   If rsdupli(0) > 0 Then
   MsgBox "Machine Number Already Exist For " & strmach, vbInformation, "HOCSMS"
   txtMachineNo.SetFocus
   Exit Sub
   End If
   rsdupli.Close
   
Dim checkdup As String
    Dim intg, j, i As Integer
    checkdup = ""
    intg = 0
    'For i = 1 To msfEntryDtl.Rows - 1
    If Trim(txtMachineNo.Text) <> "" Then
    For j = 1 To msfEntryDtl.Rows - 1
    If txtMachineNo.Text = Trim(msfEntryDtl.TextMatrix(j, 9)) And msfEntryDtl.TextMatrix(j, 0) <> msfEntryDtl.TextMatrix(msfEntryDtl.row, 0) Then
        intg = intg + 1
    End If
    Next j
    If intg >= 1 Then
    MsgBox txtMachineNo.Text & " Is Duplicated!"
    Exit Sub
    End If
    intg = 0
    End If
    'Next i

   End If
   End If
'     If Option5.Enabled = True And Option6.Enabled = True Then
'     If Option5 = False And Option6 = False Then
'     MsgBox "please select the option ESD or GSD"
'      Exit Sub
'     End If
'      ElseIf Option5.Enabled = True Then
'      MsgBox "please select the option ESD"
'       Exit Sub
'      ElseIf Option6.Enabled = True Then
'      MsgBox "please select the option GSD"
'       Exit Sub
'     End If

    
    
    Call doDelSunFlex(txtProdCat.Tag)
    Call doAssignModifiedSunDtls
    Call doAssignSunFlexGrid
        
    Call doUnlockfrm(Me)
    Call doRemoveSunCntrl
    fraSun.Visible = False
    SSTAmc.Enabled = True
    
''''''''''''''''
'    Call doModifyFlex
'    Call doAddFlexGrid
'    Call doClearText
    
End Sub

Private Sub doAssignSunFlexGrid()

Dim introw As Integer
Dim intMax As Integer
Dim iLoop As Integer

introw = msfSundtls.Rows
intMax = introw + txtSunSrNo.count


With msfSundtls
     For iLoop = introw To intMax - 1
        .Rows = .Rows + 1
        .TextMatrix(iLoop, 1) = txtProdCat.Tag  ' Sr No Corr First Dtls
        .TextMatrix(iLoop, 2) = iLoop
        .TextMatrix(iLoop, 3) = txtPrdtModel       ' Model
        .TextMatrix(iLoop, 4) = txtMachineNo         ' M/C No
        .TextMatrix(iLoop, 5) = txtHostId       ' Host Id
        .TextMatrix(iLoop, 6) = txtServType(iLoop - introw) ' Service Type
        .TextMatrix(iLoop, 7) = Format(txtCntStDtlDate(iLoop - introw), glblDateFormat) ' Con St Date
        .TextMatrix(iLoop, 8) = txtSunMonths(iLoop - introw) ' No Of Months
        .TextMatrix(iLoop, 9) = Format(txtCntEndDate(iLoop - introw), glblDateFormat) ' Con End Date
     Next iLoop
End With

End Sub

Private Function doRemoveSunCntrl()
Dim iLoop As Integer

    txtSunSrNo(0) = ""
    txtServType(0) = ""
    txtCntStDtlDate(0) = ""
    txtSunMonths(0) = ""
    txtCntEndDate(0) = ""
    
    If txtSunSrNo.count > 1 Then
       For iLoop = 1 To txtSunSrNo.count - 1
           Unload txtSunSrNo(iLoop)
           Unload txtServType(iLoop)
           Unload txtCntStDtlDate(iLoop)
           Unload txtSunMonths(iLoop)
           Unload txtCntEndDate(iLoop)
           Unload imgHelpSevType(iLoop)
           Unload lblSunAdd(iLoop)
           Unload lblSunDelete(iLoop)
       Next iLoop
    End If
    pctSunInner.Height = txtSunSrNo(0).Height
    VScrollSun.Height = txtSunSrNo(0).Height
    pctSunInner.Top = 0

End Function


Private Function doAssignModifiedSunDtls()
Dim iLoop As Integer

    With msfEntryDtl
         iLoop = .row
         .TextMatrix(iLoop, 4) = cboAMCTyp
         .TextMatrix(iLoop, 5) = txtPrdtType
         .TextMatrix(iLoop, 6) = txtPrdtMake
         .TextMatrix(iLoop, 7) = txtPrdtModel
         .TextMatrix(iLoop, 8) = txtPrdtConfig
         .TextMatrix(iLoop, 9) = txtMachineNo
         
'        .TextMatrix(iLoop, 10) = txtOrginArea
         .TextMatrix(iLoop, 12) = txtSuppArea
         .TextMatrix(iLoop, 13) = txtCustrAdd
         .TextMatrix(iLoop, 15) = txtCustrArea
         .TextMatrix(iLoop, 16) = txtCustrDept
'        .TextMatrix(iLoop, 16) = cboProdDtlCat

         .TextMatrix(iLoop, 18) = lblCustrArea.Tag
         .TextMatrix(iLoop, 19) = lblCustrDept.Tag
         
         .TextMatrix(iLoop, 21) = txtHostId
         
         .TextMatrix(iLoop, 22) = txtSunBillArea        'BillLoc
         .TextMatrix(iLoop, 23) = lblSunBillArea.Tag    'BillLoc Code
         .TextMatrix(iLoop, 27) = txtAMC
         .TextMatrix(iLoop, 29) = lblprdmodel.Tag
         
         If Option5.Value = True Then
         .TextMatrix(iLoop, 30) = "GSD"
         ElseIf Option6.Value = True Then
         .TextMatrix(iLoop, 30) = "ESD"
         End If
         .TextMatrix(iLoop, 31) = cbo_backln2
         .TextMatrix(iLoop, 32) = txt_oemvendor2
         .TextMatrix(iLoop, 33) = txt_oemrefno2
         .TextMatrix(iLoop, 34) = txt_oemhelpline2
         .TextMatrix(iLoop, 35) = txt_enddt2
         .TextMatrix(iLoop, 11) = qty.Text
         .TextMatrix(iLoop, 25) = qty.Text
         .TextMatrix(iLoop, 36) = cmb_resp2
         .TextMatrix(iLoop, 37) = cmb_resl2
         Dim strdtlslatype As String
         If cmb_sla2.ListIndex = 0 Then strdtlslatype = "N"
         If cmb_sla2.ListIndex = 1 Then strdtlslatype = "S"
         If cmb_sla2.ListIndex = 2 Then strdtlslatype = "M"
          If cmb_sla2.ListIndex = 3 Then strdtlslatype = "O"
           If cmb_sla2.ListIndex = 4 Then strdtlslatype = "P"
         If cmb_sla2.ListIndex = -1 Then strdtlslatype = ""
         .TextMatrix(iLoop, 38) = strdtlslatype
         .TextMatrix(iLoop, 39) = drp_chd2.Text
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
                Next jLoop
                msfSundtls.Rows = msfSundtls.Rows - 1
                GoTo 100
            End If
        Next iLoop
        If .TextMatrix(.Rows - 1, 1) = strConfigSrno Then msfSundtls.Rows = msfSundtls.Rows - 1
            
            
     End With
End If
End Function

Private Sub dtpAmcDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub dtpAmcStartDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub dtpAmcStartDate_LostFocus()
    Dim dtEndMonth As Date
    If Val(txtNoOfMonths) > 0 Then
       dtEndMonth = DateAdd("m", Val(txtNoOfMonths), dtpAmcStartDate)
       dtEndMonth = DateAdd("d", -1, dtEndMonth)
       dtpAmcEndDate = dtEndMonth
    End If
End Sub

Private Sub Form_Load()
     Call doFormSettings(Me)
    Call doGridSet
    Call doGridEntrySet
    Call doLoadList
    Call doGridSunDtl
    Call doLoadData("SeverDate")
    fraCtlDtl.Visible = True
    fraGrdDtl.Visible = False
    fraModify.Visible = False
    blnValidateFlag = False
   SSTAmc.TabEnabled(2) = False
    SSTAmc.TabEnabled(3) = False
    dtpAmcStartDate = glblServerDate
    dtpAmcStartDate.CustomFormat = "dd-MMM-yy"
    dtpAmcDate.CustomFormat = "dd-MMM-yy"
    dtpAmcEndDate.CustomFormat = "dd-MMM-yy"
    dtpPODate.CustomFormat = "dd-MMM-yy"
    dtpPODate = glblServerDate
    cbo_backln.ListIndex = 1
    dtprecd.Value = Date
   dtpretnd.Value = Date
   dtprecd.Value = Null
   dtpretnd.Value = Null
   dtpDummyexpdt = Date
    dtpDummyexpdt = Null
   
'    If cbo_oe.Text = "Yes" And cbo_Clari.Text = "No" Then
'Toolbar1.Enabled = True
'SSTAmc.TabEnabled(1) = True
'Else
'Toolbar1.Enabled = False
'SSTAmc.TabEnabled(1) = False
'End If
drp_chd.ListIndex = 0
drp_chd1.ListIndex = 0
drp_chd2.ListIndex = 0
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
     .Cols = 10
     
     For iLoop = 0 To 9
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
     .Text = "Con. Start Date"
             
     .Col = 8
     .ColWidth(8) = 900
     .Text = "Months"
             
     .Col = 9
     .ColWidth(9) = 2000
     .Text = "Con. End Date"
             
     
End With
End Sub

Private Function doLoadList()
Dim adrsPayMode As New ADODB.Recordset
Dim adrsSerType As New ADODB.Recordset
Dim adrsFrequency As New ADODB.Recordset
Dim strsql As String
Dim iLoop As Integer
Dim jLoop As Integer
jLoop = 0
    strsql = "Select T_BillType + ' - ' + T_BillDesc As Type,N_recordid  From Tbl_billing_type Order By N_recordid "
    Call doSqlSelect(strsql, adrsPayMode)
    
'    strsql = "Select T_Servicetype,N_recordid From tbl_ServiceType Order By N_recordid "
'    Call doSqlSelect(strsql, adrsSerType)
    
    strsql = "Select T_PMFrequency,N_recordid From tbl_PMFrequency Order By N_recordid "
    Call doSqlSelect(strsql, adrsFrequency)
    
'    Call doDataListAdd(adrsPayMode, cboModeOfPayment, "Type")
'    Call doDataListAdd(adrsSerType, cboCustType, "T_Servicetype")
    Call doDataListAdd(adrsFrequency, cboPmFrequency, "T_PMFrequency")
    Call doUserListadd(cboSlaType, "Std Agreement", "24X7 Agreement")
    Call doUserListadd(cboProgCat, "Machine", "Peripheral", "Software", "Network", "FMS")

    Call doUserListadd(cboProdDtlCat, "Machine", "Peripheral", "Software", "Network", "FMS")
    Call doUserListadd(cmb_resp, "2", "4", "6", "8", "16", "24")
    Call doUserListadd(cmb_resp1, "2", "4", "6", "8", "16", "24")
    Call doUserListadd(cmb_resp2, "2", "4", "6", "8", "16", "24")
     Call doUserListadd(cmb_resl, "4", "6", "8", "16", "24", "32", "40")
    Call doUserListadd(cmb_resl1, "4", "6", "8", "16", "24", "32", "40")
    Call doUserListadd(cmb_resl2, "4", "6", "8", "16", "24", "32", "40")
cmb_resp.ListIndex = -1
cmb_resp1.ListIndex = -1
cmb_resp2.ListIndex = -1
cmb_resl1.ListIndex = -1
cmb_resl2.ListIndex = -1
cmb_resl.ListIndex = -1

    Call doUserListadd(cboAMCTyp, "AMC", "ASC", "FMS", "ONE TIME", "ON CALL", "PS")
 
    If cboAmc.ListCount = 0 Then
    Call doUserListadd(cboAmc, "AMC", "ASC", "FMS", "ONE TIME", "ON CALL", "PS")
    End If
    If cboAmcType.ListCount = 0 Then
    Call doUserListadd(cboAmcType, "AMC", "ASC", "FMS", "ONE TIME", "ON CALL", "PS")
    End If
    Call doUserListadd(cboType, "Old Data Available", "Old Data Not Available")
    
     Call doUserListadd(cboOLSR, "Yes", "No")
     
     Call doUserListadd(cbo_oe, "Yes", "No")
     Call doUserListadd(cbo_Clari, "Yes", "No")
     Call doUserListadd(cbo_Penalty, "Yes", "No")
     Call doUserListadd(cbo_dum, "Yes", "No")
    'Call doSelDeliverables
    For iLoop = 2 To 24 Step 2
        cboResponse.AddItem iLoop
        cboResponse.ListIndex = jLoop
        cboResponse.ItemData(jLoop) = jLoop + 1
        jLoop = jLoop + 1
    Next iLoop
    cboResponse.ListIndex = -1
    jLoop = 0

    For iLoop = 2 To 120 Step 2
        cboResolution.AddItem iLoop
        cboResolution.ListIndex = jLoop
        cboResolution.ItemData(jLoop) = jLoop + 1
        jLoop = jLoop + 1
    Next iLoop
    cboResolution.ListIndex = -1
    jLoop = 0
'    For iLoop = 2 To 24 Step 2
'       cmb_resp.AddItem iLoop
'        cmb_resp.ListIndex = jLoop
'        cmb_resp.ItemData(jLoop) = jLoop + 1
'        jLoop = jLoop + 1
'    Next iLoop
'    cmb_resp.ListIndex = -1
'    jLoop = 0
'
'    For iLoop = 2 To 72 Step 2
'        cmb_resl.AddItem iLoop
'         cmb_resl.ListIndex = jLoop
'         cmb_resl.ItemData(jLoop) = jLoop + 1
'        jLoop = jLoop + 1
'    Next iLoop
'     cmb_resl.ListIndex = -1
'
'      jLoop = 0
'    For iLoop = 2 To 24 Step 2
'       cmb_resp1.AddItem iLoop
'        cmb_resp1.ListIndex = jLoop
'        cmb_resp1.ItemData(jLoop) = jLoop + 1
'        jLoop = jLoop + 1
'    Next iLoop
'    cmb_resp1.ListIndex = -1
'    jLoop = 0
'
'    For iLoop = 2 To 72 Step 2
'        cmb_resl1.AddItem iLoop
'         cmb_resl1.ListIndex = jLoop
'         cmb_resl1.ItemData(jLoop) = jLoop + 1
'        jLoop = jLoop + 1
'    Next iLoop
'     cmb_resl1.ListIndex = -1
'     jLoop = 0
'    For iLoop = 2 To 24 Step 2
'       cmb_resp2.AddItem iLoop
'        cmb_resp2.ListIndex = jLoop
'        cmb_resp2.ItemData(jLoop) = jLoop + 1
'        jLoop = jLoop + 1
'    Next iLoop
'    cmb_resp2.ListIndex = -1
'    jLoop = 0
'
'    For iLoop = 2 To 72 Step 2
'        cmb_resl2.AddItem iLoop
'         cmb_resl2.ListIndex = jLoop
'         cmb_resl2.ItemData(jLoop) = jLoop + 1
'        jLoop = jLoop + 1
'    Next iLoop
'     cmb_resl2.ListIndex = -1
     Call doUserListadd(cmb_sla, "9X6", "24X7", "8X5", "8X6", "9X5")
      Call doUserListadd(cmb_sla1, "9X6", "24X7", "8X5", "8X6", "9X5")
       Call doUserListadd(cmb_sla2, "9X6", "24X7", "8X5", "8X6", "9X5")
'    cboCustType.ListIndex = 0
    cboSlaType.ListIndex = 0
cbo_dum.ListIndex = 1
End Function

'Flex Grid For Display

Private Sub doGridSet()
Dim iLoop As Integer
With msfDisplayDtl
     .Clear
     .BackColor = udtscreenInfo.lvwBackColor
     .GridLinesFixed = flexGridFlat
     .Font = glblFontName
     .Rows = 1
     .row = 0
     .RowHeight(0) = 400
     .Cols = 27
     
     For iLoop = 0 To 26
         .Col = iLoop
         .CellBackColor = RGB(255, 255, 200)
         .CellForeColor = RGB(132, 0, 0)
         .CellFontBold = True
         .CellAlignment = flexAlignCenterCenter
     Next
     .Col = 0
     .ColWidth(0) = 285
     .Text = ""
     
     .Col = 1
     .ColWidth(1) = 1500
     .Text = "Warr End Date"
         
     .Col = 2
     .ColWidth(2) = 0
     .Text = "Record ID "
     
     .Col = 3
     .ColWidth(3) = 0
     .Text = "Config. No."
     
     .Col = 4
     .ColWidth(4) = 0
     .Text = "Product Type "
          
     .Col = 5
     .ColWidth(5) = 1000
     .Text = "Make"
     
     .Col = 6
     .ColWidth(6) = 1500
     .Text = "Model "
     
     .Col = 7
     .ColWidth(7) = 2000
     .Text = "Config. "
     
     .Col = 8
     .ColWidth(8) = 2000
     .Text = "Machine No "
            
     .Col = 9
     .ColWidth(9) = 0
     .Text = "Originating Area "
      
     .Col = 10
     .ColWidth(10) = 1800
     .Text = "Supporting Area "
    
     .Col = 11
     .ColWidth(11) = 0
     .Text = "Customer Address "
 
     .Col = 12
     .ColWidth(12) = 1800
     .Text = "Customer Area "
     
     .Col = 13
     .ColWidth(13) = 1200
     .Text = "Cust. Dept"
     
     .Col = 14
     .ColWidth(14) = 0
     .Text = "Area Code"
     
     .Col = 15
     .ColWidth(15) = 0
     .Text = "Dept Code"
     
     .Col = 16
     .ColWidth(16) = 2000
     .Text = "Contract Type"
     
     .Col = 17
     .ColWidth(17) = 0
     .Text = "Machine Type"
     
     .Col = 18
     .ColWidth(18) = 0
     .Text = "Con Flag"
     
     .Col = 19
     .ColWidth(19) = 0
     .Text = "Host Id"
     
     '''''''''''''''''''

     .Col = 20
     .ColWidth(20) = 0
     .Text = "BillLoc"
     
     .Col = 21
     .ColWidth(21) = 0
     .Text = "BillLocCode"
     
     .Col = 22
     .ColWidth(22) = 0
     .Text = "NoEng"
     
     .Col = 23
     .ColWidth(23) = 0
     .Text = "Site Name"
     
     .Col = 24
     .ColWidth(24) = 0
     .Text = "SkillSet"
     
     .Col = 25
     .ColWidth(25) = 1500
     .Text = "AMC VALUE"
        
     
     .Col = 26
     .ColWidth(26) = 0
     .Text = "Modelcode"
     
    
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
     .Cols = 44
     .AllowUserResizing = flexResizeColumns
     
     For iLoop = 0 To 43
         .Col = iLoop
         .CellBackColor = RGB(255, 255, 200)
         .CellForeColor = RGB(132, 0, 0)
         .CellFontBold = True
         .CellAlignment = flexAlignCenterCenter
     Next
     .Col = 0
     .ColWidth(0) = 500
     .Text = "S.No"
     
     .Col = 1
     .ColWidth(1) = 0
     .Text = "Config No."
     
     .Col = 2
     .ColWidth(2) = 285
     .Text = ""
      
         
     .Col = 3
     .ColWidth(3) = 0
     .Text = "Type"
     
     .Col = 4
     .ColWidth(4) = 1000
     .Text = "AMC Type"
     
     .Col = 5
     .ColWidth(5) = 0
     .Text = "Product Type"
          
     .Col = 6
     .ColWidth(6) = 0
     .Text = "Make"
     
     .Col = 7
     .ColWidth(7) = 1500
     .Text = "Model"
             
     .Col = 8
     .ColWidth(8) = 2000
     .Text = "Config."
             
     .Col = 9
     .ColWidth(9) = 2000
     .Text = "M/C No."
           
     .Col = 10
     .ColWidth(10) = 0
     .Text = "Originating Area"
            
     .Col = 11
     .ColWidth(11) = 1700
     .Text = "Quantity"
     
     .Col = 12
     .ColWidth(12) = 1700
     .Text = "Supporting Area"
      
     .Col = 13
     .ColWidth(13) = 2000
     .Text = "Customer Address"
            
     .Col = 14
     .ColWidth(14) = 0
     .Text = "Renewal Flag"
       
     .Col = 15
     .ColWidth(15) = 1800
     .Text = "Customer Area"
 
     .Col = 16
     .ColWidth(16) = 1200
     .Text = "Cust. Dept"
     
     .Col = 17
     .ColWidth(17) = 0
     .Text = "M/C Category"
     
     .Col = 18
     .ColWidth(18) = 0
     .Text = "CustAreaCode"

     .Col = 19
     .ColWidth(19) = 0
     .Text = "CustDepCode"
     
     .Col = 20
     .ColWidth(20) = 0
     .Text = "ConRecId"
     
     .Col = 21
     .ColWidth(21) = 0
     .Text = "ConSrNo"

     .Col = 22
     .ColWidth(22) = 0
     .Text = "Host Id"
     
     ''''''''''''''''''
     .Col = 23
     .ColWidth(23) = 0
     .Text = "BillLoc"
     
     .Col = 24
     .ColWidth(24) = 0
     .Text = "BillLocCode"
     
     .Col = 25
     .ColWidth(25) = 0
     .Text = "NoEng"
     
     .Col = 26
     .ColWidth(26) = 0
     .Text = "Site Name"
     
'     .Col = 26
'     .ColWidth(26) = 0
'     .Text = "M/C No"
     
     .Col = 27
     .ColWidth(27) = 0
     .Text = "SkillSet"
     
     .Col = 28
     .ColWidth(28) = 1500
     .Text = "AMC VALUE"
     
     .Col = 29
     .ColWidth(29) = 0
     .Text = "ModelRecId"
      .Col = 30
     .ColWidth(30) = 1500
     .Text = "Division"
       .Col = 31
     .ColWidth(31) = 1500
     .Text = "Backline"
     .Col = 32
     .ColWidth(32) = 1500
     .Text = "OEM/Vendor "
     .Col = 33
     .ColWidth(33) = 1500
     .Text = "OEM/Vendor Ref No."
     .Col = 34
     .ColWidth(34) = 1500
     .Text = "OEM/Vendor Helpline No."
     .Col = 35
     .ColWidth(35) = 1500
     .Text = "End Date."
     .Col = 36
     .ColWidth(36) = 1500
     .Text = "Response."
     .Col = 37
     .ColWidth(37) = 1500
     .Text = "Resolution."
     .Col = 38
     .ColWidth(38) = 1500
     .Text = "SLA."
     .Col = 39
     .ColWidth(39) = 1500
     .Text = "Assign To CHD"
     .Col = 40
     .ColWidth(40) = 1500
     .Text = "Start Date"
     .Col = 41
     .ColWidth(41) = 1500
     .Text = "End Date"
      .Col = 42
     .ColWidth(42) = 1500
     .Text = "Rpt Date"
      .Col = 43
     .ColWidth(42) = 1500
     .Text = "STATUS"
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

Private Sub imgHelpBillLoc_Click(Index As Integer)
    If cboOLSR.ListIndex = 1 Then Exit Sub
    If Trim(txtBillValue) = "" Then
       Call doMsgDisplay("ASSL9999", "Enter Billing Value")
       Exit Sub
    End If
    Call doSelBilLocation(True, txtBillLoc(Index), Index)
    
End Sub

Private Sub imgHelpBillingArea_Click()
    Call doSelBillingArea(True)
End Sub

Private Function doSelBillingArea(blnFlag As Boolean)
Dim strsql As String
    strsql = " Select T_AName,T_sourceid FROM tbl_Area Order By T_AName "
    Call frmLstVew.dolvwcommonadd(strsql, "Location List", Replace(Trim(txtBillingArea), "'", "''"), blnFlag)
    txtBillingArea.Text = strSelName
    lblBillingArea.Tag = strSelCode
   
End Function

'Private Sub imgHelpBillingLoc_Click()
'    Call doSelBillingLocation(True)
'End Sub

'Private Function doSelBillingLocation(blnFlag As Boolean)
'Dim strsql As String
'    strsql = " Select T_AName,T_sourceid FROM tbl_Area Order By T_AName "
'
'    Call frmLstVew.dolvwcommonadd(strsql, "Location List", Replace(Trim(txtBillingLocation), "'", "''"), blnFlag)
'    txtBillingLocation.Text = strSelName
'    lblBillLoc.Tag = strSelCode
'
'End Function

Private Sub imgHelpConNo_Click()
    msfDisplayDtl.Rows = 1
    Call doSelConNo(True)
End Sub

Private Function doSelConNo(blnFlag As Boolean)

Dim strsql As String
    If optW2A = True Then
       strsql = " Select distinct a.T_ICNo,a.T_ICNo  From  Tbl_installation as a," & _
                " Tbl_installation_OldConfiguration as b  Where  a.n_recordid =b.n_recordid And " & _
                " a.T_CustCode ='" & lblCustName.Tag & "' And a.T_AreaCode ='" & lblArea.Tag & "' " & _
                " And a.T_DeptCode ='" & lblDept.Tag & "' And b.T_conflag='N' "
       
       If cboDate <> "" Then strsql = strsql & " AND a.D_InstallDate = " & glblDateConnect & Format(cboDate, glblDateFormat) & glblDateConnect & " "
       
    ElseIf optA2A = True Then
       strsql = " Select distinct a.T_AMCContractNumber,a.T_AMCContractNumber From  " & _
                " Tbl_Amc_Header_ho as a,Tbl_Amc_Detail_Ho as b  Where  a.n_recordid =b.n_recordid And " & _
                " a.T_CustCode ='" & lblCustName.Tag & "' And a.T_AreaCode ='" & lblArea.Tag & "' " & _
                " And a.T_DeptCode ='" & lblDept.Tag & "' And b.T_conflag='N'"
        If cboDate <> "" Then strsql = strsql & " AND  a.D_AMCContractDate  = " & glblDateConnect & Format(cboDate, glblDateFormat) & glblDateConnect & " "
        If strMode = "MODIFY" Then strsql = strsql & " AND  a.T_AMCContractNumber  <> '" & Trim(txtAmcContractNumber) & "'"
   End If
   
   Call frmLstVew.dolvwcommonadd(strsql, "Contract No List", Replace(Trim(txtConNo), "'", "''"), blnFlag)
   txtConNo = strSelName
   If strSelName <> "" Then Call doLoadOldRecord
   
End Function

Private Sub imgHelpCstArea_Click()

If Trim(txtSupArea.Text) = "" Then
 MsgBox "please select Supporting Location"
 txtSupArea.SetFocus
 Exit Sub
Else
    Call doSelArea(True, txtCstArea, txtSupArea)
End If
End Sub

Private Sub imgHelpCstDept_Click()
    Call doSelDept(True, txtCstDept)
End Sub

Private Sub imgHelpCustArea_Click()
If Trim(txtSupLoc.Text) = "" Then
 MsgBox "please select Supporting Location"
 txtSupLoc.SetFocus
 Exit Sub
Else
 Call doSelArea(True, txtCustArea, txtSupLoc)
End If
End Sub

Private Function doSelArea(blnFlag As Boolean, txtName As Control, supparea As String)
   Dim strsql As String
    Dim adrssupploc As New ADODB.Recordset
    strsql = "select * from tbl_area where T_AName = '" & supparea & "'"
    Call doSqlSelect(strsql, adrssupploc)
    
    Do While Not adrssupploc.EOF = True
    strsql = " Select T_AreaName,T_AreaCode FROM tbl_CustArea where T_sourceid = '" & adrssupploc!t_sourceid & "' and T_AreaCode not in (select acode from tbl_areadupli) Order By T_AreaName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Area List", Replace(Trim(txtName), "'", "''"), blnFlag)
    txtName.Text = strSelName
    If txtName.Name = "txtCustArea" Then lblCustArea.Tag = strSelCode
'       txtAddress = strSelName
'    End If
    If txtName.Name = "txtCstArea" Then lblCstArea.Tag = strSelCode
    If txtName.Name = "txtCustrArea" Then lblCustrArea.Tag = strSelCode
    adrssupploc.MoveNext
    Loop
End Function

Private Sub imgHelpCustDept_Click()
    Call doSelDept(True, txtCustDept)
End Sub

Private Function doSelDept(blnFlag As Boolean, txtName As Control)
Dim strsql As String
    strsql = " Select T_DeptName,T_DeptCode FROM tbl_CustDept Order By T_DeptName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Department List", Replace(Trim(txtName), "'", "''"), blnFlag)
    txtName = strSelName
    If txtName.Name = "txtCustDept" Then lblCustDept.Tag = strSelCode
    If txtName.Name = "txtCstDept" Then lblCstDept.Tag = strSelCode
    If txtName.Name = "txtCustrDept" Then lblCustrDept.Tag = strSelCode
    
End Function

Private Sub imgHelpCustrArea_Click()
If Trim(txtSuppArea) = "" Then
 MsgBox "please select Supporting Location"
 txtSuppArea.SetFocus
 Exit Sub
Else
    Call doSelArea(True, txtCustrArea, txtSuppArea)
End If
End Sub

Private Sub imgHelpCustrDept_Click()
    Call doSelDept(True, txtCustrDept)
End Sub

Private Sub imgHelpDetOEMvend1_Click()
 Call doSelMake(True, txt_oemvendor1)
End Sub

Private Sub imgHelpDetProdMake_Click()
    Call doSelMake(True, txtPrdMak)
    txtPrdMdl = ""
    lblModel2.Tag = ""
End Sub

Private Sub imgHelpDetProType_Click()
    Call doSelDtlType(True)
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
      
    If cboProdDtlCat.ListIndex = 4 Then strsql = strsql & "  Where T_Flag ='F'"
  
    strsql = strsql & "  Order By T_MType "
      
    Call frmLstVew.dolvwcommonadd(strsql, "M/C Type List", Replace(Trim(txtprdtyp), "'", "''"), blnFlag)
    txtprdtyp = strSelName
    txtprdtyp.Tag = strSelCode
    
    txtPrdModel = ""
    lblModel2.Tag = ""
    
End Function

Private Sub ImgHelpLoc_Click(Index As Integer)
    If cboOLSR.ListIndex = 1 Then Exit Sub
    If Trim(txtBillValue) = "" Then
       Call doMsgDisplay("ASSL9999", "Enter Billing Value")
       Exit Sub
    End If
    
    Call doSelBilLocation(True, txtLoc(Index), Index)
End Sub

Private Function doSelBilLocation(blnFlag As Boolean, txtName As Control, Index As Integer)
Dim strsql As String
    strsql = " Select T_AName,T_sourceid FROM tbl_Area Order By T_AName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Location List", Replace(Trim(txtName), "'", "''"), blnFlag)
    txtName.Text = strSelName
    txtName.Tag = strSelCode
   
End Function

'Private Sub imgHelpManage_Click()
'    Call doSelCustomer
'End Sub

Private Sub imgHelpOEMvend_Click()
  Call doSelMake(True, txt_oemvendor)
End Sub

Private Sub imgHelpOEMvend1_Click()
   Call doSelMake(True, txt_oemvendor1)
End Sub

Private Sub imgHelpOEMvend2_Click()
   Call doSelMake(True, txt_oemvendor2)
End Sub

'Private Sub imgHelpOrgArea_Click()
'    Call doSelLocation(True, txtorgArea)
'End Sub

'Private Sub imgHelpOrgiArea_Click()
'    Call doSelLocation(True, txtOrginArea)
'End Sub

Private Sub imgHelpOrgLoc_Click()
    Call doSellocation(True, txtOrgLoc)
End Sub

Private Function doSellocation(blnFlag As Boolean, txtName As Control)
Dim strsql As String
Dim strreg As String
Dim adrsolsrMode As New ADODB.Recordset
strsql = "select * from tbl_amc_header_ho where t_amccontractnumber  = '" & txtAmcContractNumber & "'"
Call doSqlSelect(strsql, adrsolsrMode)
If adrsolsrMode!T_OlsrFlag = "N" Then
 If Left(adrsolsrMode!T_OriginatingAreaCode, 2) = "DE" Or Left(adrsolsrMode!T_OriginatingAreaCode, 2) = "CE" Then
     strsql = " Select T_AName,T_sourceid FROM tbl_Area where left(T_sourceid,2) in('DE','CE')  Order By T_AName "
 Else
    strsql = " Select T_AName,T_sourceid FROM tbl_Area where left(T_sourceid,2)= '" & Left(adrsolsrMode!T_OriginatingAreaCode, 2) & "' Order By T_AName "
    End If
ElseIf adrsolsrMode!T_OlsrFlag = "Y" Then
strreg = ""
If adrsolsrMode!t_tns_per > 0 Then
strreg = strreg + "'TamilNadu',"
End If
If adrsolsrMode!t_del_per > 0 Then
strreg = strreg + "'North',"
End If
If adrsolsrMode!t_guj_per > 0 Then
strreg = strreg + "'Gujarat',"
End If
If adrsolsrMode!t_mum_per > 0 Then
strreg = strreg + "'Mumbai',"
End If
If adrsolsrMode!t_pun_per > 0 Then
strreg = strreg + "'Pune',"
End If
If adrsolsrMode!t_kol_per > 0 Then
strreg = strreg + "'East',"
End If
If adrsolsrMode!t_hyd_per > 0 Then
strreg = strreg + "'Hyderabad',"
End If
If adrsolsrMode!t_ban_per > 0 Then
strreg = strreg + "'Bangalore',"
End If
If adrsolsrMode!t_tnn_per > 0 Then
strreg = strreg + "'TamilNadu',"
End If
If adrsolsrMode!t_ker_per > 0 Then
strreg = strreg + "'Kerala',"
End If

If Right(strreg, 1) = "," Then
strreg = Left(strreg, Len(strreg) - 1)
End If
'MsgBox strreg
 strsql = " Select T_AName,T_sourceid FROM tbl_Area WHERE t_region_name IN (" & strreg & ") Order By T_AName "
End If
 Call frmLstVew.dolvwcommonadd(strsql, "Location List", Replace(Trim(txtName), "'", "''"), blnFlag)
    txtName.Text = strSelName
    lblSupLoc.Tag = strSelCode
'    txtName.Tag = strSelCode
    If txtName.Name = "txtOrgLoc" Then lblOrgLoc.Tag = strSelCode
    If txtName.Name = "txtSupLoc" Then lblSupLoc.Tag = strSelCode
    
End Function

Private Sub imgHelpPayMode_Click()
    Call doSelPayMode(True)
    Call doRemoveCntrl
    txtNoOfMonths = ""
End Sub

Private Function doSelPayMode(blnFlag As Boolean)
Dim adrsPayMode As New ADODB.Recordset
Dim strsql As String
    
    strsql = "Select T_BillType + ' - ' + T_BillDesc As Type,N_recordid  From Tbl_billing_type Order By N_recordid "
    Call frmLstVew.dolvwcommonadd(strsql, "Mode Of Payment", Replace(Trim(txtPayMode), "'", "''"), blnFlag)
    
    txtPayMode = strSelName
    
End Function

Private Sub imgHelpPrdMake_Click()
    Call doSelMake(True, txtPrdMake)
    txtPrdModel = ""
    lblModel1.Tag = ""
End Sub

Private Function doSelMake(blnFlag As Boolean, txtName As Control)
Dim strsql As String

    strsql = " Select T_VendorName,N_Recordid FROM Tbl_Vendor Order By T_VendorName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Make List", Replace(Trim(txtName), "'", "''"), blnFlag)
    txtName = strSelName
    txtName.Tag = strSelCode
    
    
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
      
      
      
    Call frmLstVew4model.dolvwcommonadd(strsql, "Model List", Replace(Trim(txtPrdModel), "'", "''"), blnFlag, txtPrdMake, txtPrdType)
    txtPrdModel = strSelName
    lblModel1.Tag = strSelCode
    If Len(txtPrdModel) = 0 Then
    txtPrdModel.SetFocus
    End If
End Function

Private Sub imgHelpPrdType_Click()
    Call doSelType(True)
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
      
    If cboProgCat.ListIndex = 4 Then strsql = strsql & "  Where T_Flag ='F'"
  
    strsql = strsql & "  Order By T_MType "
      
    Call frmLstVew.dolvwcommonadd(strsql, "M/C Type List", Replace(Trim(txtPrdType), "'", "''"), blnFlag)
    txtPrdType = strSelName
    txtPrdType.Tag = strSelCode
    
    txtPrdModel = ""
    lblModel1.Tag = ""
End Function

Private Sub imgHelpProdModel_Click()
    Call doSelDtlModel(True)
End Sub

Private Function doSelDtlModel(blnFlag As Boolean)
Dim strsql As String

    If Trim(txtprdtyp) = "" Then
       Call doMsgDisplay("ASSL2010", "Product Type")
       Exit Function
    ElseIf Trim(txtPrdMak) = "" Then
       Call doMsgDisplay("ASSL2010", "Product Make")
       Exit Function
    End If
    
    strsql = " Select t_machinemodelname,N_recordid FROM Tbl_machine_model Where N_recordid not in (00811,00404,05418,00846,00400,00625,00402,00403,00406,00407,00408,00367,00707,00129,00712,00412,02237,03579,06028,00656,00413,00809,03152,03578,00646,04980,02257,02256,02259,03752,02253,02251,02252,00390,01086,00905,00789,00090,00395,00570,00671,01465,00096,04972,00109,04882,01493,00330,00814,00091,00111,00855,00854,03425,01494,04350,04991,02469,00115,04473,00953,02255,00692,00401,00652,00653,00943,00658,04688,00938,00944,00123,03151,01063,03505,00906,00612,02244,00546,01135,00640,00974,00572,00341,00392,00923,00393,00342,04046,00097,00396,00397,00098,00398,04501,02151,00920,00921,00651,00899,00962,00851,00734,00922,02241,00935,00384,00611,00887) and " & _
             " t_mtype ='" & Trim(txtprdtyp) & "' And t_vendorname ='" & Trim(txtPrdMak) & "' " & _
             " Order By t_machinemodelname "
            
    Call frmLstVew4model.dolvwcommonadd(strsql, "Model List", Replace(Trim(txtPrdMdl), "'", "''"), blnFlag, txtPrdMak, txtprdtyp)
    txtPrdMdl = strSelName
    lblModel2.Tag = strSelCode
    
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

Private Sub imgHelpSunBillArea_Click()
    Call doSelSunBillLocation(True)
End Sub

Private Function doSelSunBillLocation(blnFlag As Boolean)
Dim strsql As String
    strsql = " Select T_AName,T_sourceid FROM tbl_Area Order By T_AName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Location List", Replace(Trim(txtSunBillArea), "'", "''"), blnFlag)
    txtSunBillArea = strSelName
    lblSunBillArea.Tag = strSelCode
    
End Function

Private Sub imgHelpSunModel_Click()
        Call doSelSunModel(True)
End Sub

Private Function doSelSunModel(blnFlag As Boolean)
Dim strsql As String

    If Trim(txtPrdtType) = "" Then
       Call doMsgDisplay("ASSL2010", "Product Type")
       Exit Function
    End If
    
    strsql = " Select t_machinemodelname,N_recordid FROM Tbl_machine_model Where N_recordid not in (00811,00404,05418,00846,00400,00625,00402,00403,00406,00407,00408,00367,00707,00129,00712,00412,02237,03579,06028,00656,00413,00809,03152,03578,00646,04980,02257,02256,02259,03752,02253,02251,02252,00390,01086,00905,00789,00090,00395,00570,00671,01465,00096,04972,00109,04882,01493,00330,00814,00091,00111,00855,00854,03425,01494,04350,04991,02469,00115,04473,00953,02255,00692,00401,00652,00653,00943,00658,04688,00938,00944,00123,03151,01063,03505,00906,00612,02244,00546,01135,00640,00974,00572,00341,00392,00923,00393,00342,04046,00097,00396,00397,00098,00398,04501,02151,00920,00921,00651,00899,00962,00851,00734,00922,02241,00935,00384,00611,00887) and " & _
             " t_mtype ='" & Trim(txtPrdtType) & "' And t_vendorname ='" & Trim(txtPrdtMake) & "' " & _
             " Order By t_machinemodelname "
            
    Call frmLstVew4model.dolvwcommonadd(strsql, "Model List", Replace(Trim(txtPrdtModel), "'", "''"), blnFlag, txtPrdtMake, txtPrdtType)
    txtPrdtModel = strSelName
    lblprdmodel.Tag = strSelCode
    
End Function

Private Sub imgHelpSunType_Click()
        Call doSelSunType(True)
End Sub

Private Function doSelSunType(blnFlag As Boolean)
Dim strsql As String

    strsql = " Select T_MType,N_recordid FROM Tbl_Machine_Type "
      
    If txtProdCat = "Machine" Then strsql = strsql & "  Where T_Flag ='M'"
    
    If txtProdCat = "Peripheral" Then strsql = strsql & "  Where T_Flag ='P'"
    
    If txtProdCat = "Software" Then strsql = strsql & "  Where T_Flag ='S'"
    
    If txtProdCat = "Network" Then strsql = strsql & "  Where T_Flag ='N'"
      
    strsql = strsql & "  Order By T_MType "
      
    Call frmLstVew.dolvwcommonadd(strsql, "M/C Type List", Replace(Trim(txtPrdtType), "'", "''"), blnFlag)
    txtPrdtType = strSelName
    lblprdtype.Tag = strSelCode
    
    txtPrdtModel = ""
    lblprdmodel.Tag = ""
End Function

Private Sub imgHelpSupArea_Click()
txtCstArea = ""
    Call doSellocation(True, txtSupArea)
End Sub

Private Sub imgHelpSupLOc_Click()
txtCustArea = ""
    Call doSellocation(True, txtSupLoc)
End Sub

Private Sub imgHelpSuppArea_Click()
txtCustrArea.Text = ""
    Call doSellocation(True, txtSuppArea)
End Sub



Private Sub Label49_Click()

End Sub

Private Sub Label49_DragOver(Source As Control, X As Single, Y As Single, State As Integer)

End Sub


Private Sub Label15_Click()

End Sub

Private Sub Label7_Click()

End Sub

Private Sub lblAdd_Click(Index As Integer)
Dim dblAmount As Double
Dim iLoop As Integer
    For iLoop = 0 To txtBillSNo.count - 1
        dblAmount = dblAmount + Val(txtAmount(iLoop))
    Next iLoop
    If dblAmount >= Val(txtContractValue) Then
       Call doMsgDisplay("ASSL9999", "Maximum Amount Accepted is Rs. " & Val(txtContractValue))
       Exit Sub
    End If
    
    If Trim(txtToDate(txtBillSNo.count - 1)) = "" Then
       Call doMsgDisplay("ASSL2025", "To Date")
       If txtToDate(txtBillSNo.count - 1).Enabled = True Then txtToDate(txtBillSNo.count - 1).SetFocus
       Exit Sub
    ElseIf Trim(txtAmount(txtBillSNo.count - 1)) = "" Or Val(txtAmount(txtBillSNo.count - 1)) = 0 Then
       Call doMsgDisplay("ASSL2025", "Amount")
       If txtAmount(txtBillSNo.count - 1).Enabled = True Then txtAmount(txtBillSNo.count - 1).SetFocus
       Exit Sub
    ElseIf Trim(txtPayDate(txtBillSNo.count - 1)) = "" Then
       Call doMsgDisplay("ASSL2025", "Payment Date")
       If txtPayDate(txtBillSNo.count - 1).Enabled = True Then txtPayDate(txtBillSNo.count - 1).SetFocus
       Exit Sub
    End If
    
    If Mid(txtPayMode, 1, 2) = "PP" Then Call doAddCtrls
    txtFrDate(txtBillSNo.count - 1) = DateAdd("d", 1, txtToDate(txtBillSNo.count - 2))
    txtFrDate(txtBillSNo.count - 1) = Format(txtFrDate(txtBillSNo.count - 1), glblDateFormat)
End Sub

'Private Function doAddCtrls()
'Dim intIndx As Integer
'intIndx = txtBillSNo.count
'
'VScrollBilling.Container = pctOuter
'If VScrollBilling.Height + txtBillSNo(0).Height >= pctOuter.Height Then
'   VScrollBilling.Height = pctOuter.Height
'   VScrollBilling.Visible = True
'Else
'   VScrollBilling.Height = VScrollBilling.Height + txtBillSNo(0).Height
'   VScrollBilling.Visible = True
'End If
'
'Load txtBillSNo(intIndx)
'     txtBillSNo(intIndx).Top = txtBillSNo(intIndx - 1).Top + txtBillSNo(intIndx - 1).Height
'     txtBillSNo(intIndx).Left = txtBillSNo(intIndx - 1).Left
'     txtBillSNo(intIndx).Container = pctInner
'     txtBillSNo(intIndx).TabIndex = txtBillSNo(intIndx - 1).TabIndex + 1
'     txtBillSNo(intIndx).Tag = ""
'     txtBillSNo(intIndx) = ""
'     txtBillSNo(intIndx).Visible = True
'
'Load txtFrDate(intIndx)
'     txtFrDate(intIndx).Top = txtFrDate(intIndx - 1).Top + txtFrDate(intIndx - 1).Height
'     txtFrDate(intIndx).Left = txtFrDate(intIndx - 1).Left
'     txtFrDate(intIndx).Container = pctInner
'     txtFrDate(intIndx) = ""
'     txtFrDate(intIndx).TabIndex = txtBillSNo(intIndx).TabIndex + 1
'     txtFrDate(intIndx).Visible = True
'
'Load txtToDate(intIndx)
'     txtToDate(intIndx).Top = txtToDate(intIndx - 1).Top + txtToDate(intIndx - 1).Height
'     txtToDate(intIndx).Left = txtToDate(intIndx - 1).Left
'     txtToDate(intIndx).Container = pctInner
'     txtToDate(intIndx) = ""
'     txtToDate(intIndx).TabIndex = txtFrDate(intIndx).TabIndex + 1
'     txtToDate(intIndx).Visible = True
'
'Load txtAmount(intIndx)
'     txtAmount(intIndx).Top = txtAmount(intIndx - 1).Top + txtAmount(intIndx - 1).Height
'     txtAmount(intIndx).Left = txtAmount(intIndx - 1).Left
'     txtAmount(intIndx).Container = pctInner
'     txtAmount(intIndx) = ""
'     txtAmount(intIndx).TabIndex = txtToDate(intIndx).TabIndex + 1
'     txtAmount(intIndx).Visible = True
'
'Load txtPayDate(intIndx)
'     txtPayDate(intIndx).Top = txtPayDate(intIndx - 1).Top + txtPayDate(intIndx - 1).Height
'     txtPayDate(intIndx).Left = txtPayDate(intIndx - 1).Left
'     txtPayDate(intIndx).Container = pctInner
'     txtPayDate(intIndx) = ""
'     txtPayDate(intIndx).TabIndex = txtAmount(intIndx).TabIndex + 1
'     txtPayDate(intIndx).Visible = True
'
'Load lblDelete(intIndx)
'     lblDelete(intIndx).FontSize = 10
'     lblDelete(intIndx).FontBold = True
'     lblDelete(intIndx).Top = lblDelete(intIndx - 1).Top + txtBillSNo(intIndx - 1).Height
'     lblDelete(intIndx).Left = lblDelete(intIndx - 1).Left
'     lblDelete(intIndx).Container = pctInner
'     lblDelete(intIndx).Visible = True
'
'Load lblAdd(intIndx)
'     lblAdd(intIndx).FontSize = 10
'     lblAdd(intIndx).FontBold = True
'     lblAdd(intIndx).Top = lblAdd(intIndx - 1).Top + txtBillSNo(intIndx - 1).Height
'     lblAdd(intIndx).Left = lblAdd(intIndx - 1).Left
'     lblAdd(intIndx).Container = pctInner
'     lblAdd(intIndx).Visible = True
'
'     txtBillSNo(0) = 1
'     txtBillSNo(intIndx) = intIndx + 1
'     pctInner.Height = txtBillSNo(intIndx).Top + txtBillSNo(intIndx).Height
'
'If pctInner.Height > pctOuter.Height Then
'   VScrollBilling.Max = pctInner.Height - pctOuter.Height
'End If
'End Function
Private Function doAddCtrls()
Dim intIndx As Integer
intIndx = txtBillSNo.count

'VScrollBilling.Container = pctOuter
'If VScrollBilling.Height + txtBillSNo(0).Height >= pctOuter.Height Then
'   VScrollBilling.Height = pctOuter.Height
'   VScrollBilling.Visible = True
'Else
'   VScrollBilling.Height = VScrollBilling.Height + txtBillSNo(0).Height
'   VScrollBilling.Visible = True
'End If

Load txtBillSNo(intIndx)
     txtBillSNo(intIndx).Top = txtBillSNo(intIndx - 1).Top + txtBillSNo(intIndx - 1).Height
     txtBillSNo(intIndx).Left = txtBillSNo(intIndx - 1).Left
     txtBillSNo(intIndx).Container = pctInner
     txtBillSNo(intIndx).TabIndex = txtBillSNo(intIndx - 1).TabIndex + 1
     txtBillSNo(intIndx).Tag = ""
     txtBillSNo(intIndx) = ""
     txtBillSNo(intIndx).Visible = True

Load txtBillSupLoc(intIndx)
     txtBillSupLoc(intIndx).Top = txtBillSupLoc(intIndx - 1).Top + txtBillSupLoc(intIndx - 1).Height
     txtBillSupLoc(intIndx).Left = txtBillSupLoc(intIndx - 1).Left
     txtBillSupLoc(intIndx).Container = pctInner
     txtBillSupLoc(intIndx).TabIndex = txtBillSNo(intIndx - 1).TabIndex + 1
     txtBillSupLoc(intIndx).Tag = ""
     txtBillSupLoc(intIndx) = ""
     txtBillSupLoc(intIndx).Visible = True

Load imgHelpBillSupLoc(intIndx)
     imgHelpBillSupLoc(intIndx).Top = imgHelpBillSupLoc(intIndx - 1).Top + imgHelpBillSupLoc(intIndx - 1).Height
     imgHelpBillSupLoc(intIndx).Left = imgHelpBillSupLoc(intIndx - 1).Left
     imgHelpBillSupLoc(intIndx).Container = pctInner
     imgHelpBillSupLoc(intIndx).Visible = True

Load txtFrDate(intIndx)
     txtFrDate(intIndx).Top = txtFrDate(intIndx - 1).Top + txtFrDate(intIndx - 1).Height
     txtFrDate(intIndx).Left = txtFrDate(intIndx - 1).Left
     txtFrDate(intIndx).Container = pctInner
     txtFrDate(intIndx) = ""
     txtFrDate(intIndx).TabIndex = txtBillSNo(intIndx).TabIndex + 1
     txtFrDate(intIndx).Visible = True

Load txtToDate(intIndx)
     txtToDate(intIndx).Top = txtToDate(intIndx - 1).Top + txtToDate(intIndx - 1).Height
     txtToDate(intIndx).Left = txtToDate(intIndx - 1).Left
     txtToDate(intIndx).Container = pctInner
     txtToDate(intIndx) = ""
     txtToDate(intIndx).TabIndex = txtFrDate(intIndx).TabIndex + 1
     txtToDate(intIndx).Visible = True
     
Load txtAmount(intIndx)
     txtAmount(intIndx).Top = txtAmount(intIndx - 1).Top + txtAmount(intIndx - 1).Height
     txtAmount(intIndx).Left = txtAmount(intIndx - 1).Left
     txtAmount(intIndx).Container = pctInner
     txtAmount(intIndx) = ""
     txtAmount(intIndx).TabIndex = txtToDate(intIndx).TabIndex + 1
     txtAmount(intIndx).Visible = True

Load txtPayDate(intIndx)
     txtPayDate(intIndx).Top = txtPayDate(intIndx - 1).Top + txtPayDate(intIndx - 1).Height
     txtPayDate(intIndx).Left = txtPayDate(intIndx - 1).Left
     txtPayDate(intIndx).Container = pctInner
     txtPayDate(intIndx) = ""
     txtPayDate(intIndx).TabIndex = txtAmount(intIndx).TabIndex + 1
     txtPayDate(intIndx).Visible = True
     
Load lblDelete(intIndx)
     lblDelete(intIndx).FontSize = 10
     lblDelete(intIndx).FontBold = True
     lblDelete(intIndx).Top = lblDelete(intIndx - 1).Top + txtBillSNo(intIndx - 1).Height
     lblDelete(intIndx).Left = lblDelete(intIndx - 1).Left
     lblDelete(intIndx).Container = pctInner
     lblDelete(intIndx).Visible = True

Load lblAdd(intIndx)
     lblAdd(intIndx).FontSize = 10
     lblAdd(intIndx).FontBold = True
     lblAdd(intIndx).Top = lblAdd(intIndx - 1).Top + txtBillSNo(intIndx - 1).Height
     lblAdd(intIndx).Left = lblAdd(intIndx - 1).Left
     lblAdd(intIndx).Container = pctInner
     lblAdd(intIndx).Visible = True
        
     txtBillSNo(0) = 1
     txtBillSNo(intIndx) = intIndx + 1
     pctInner.Height = txtBillSNo(intIndx).Top + txtBillSNo(intIndx).Height

If pctInner.Height > pctOuter.Height Then
   'VScrollBilling.Max = pctInner.Height - pctOuter.Height
End If
End Function


Private Sub lblDelete_Click(Index As Integer)
    If Mid(txtPayMode, 1, 2) = "PP" Then Call doDeleteCntrl(Index)
End Sub


'Private Function doRemoveCntrl()
'Dim iLoop As Integer
'
'    txtBillSNo(0) = 1
'    txtFrDate(0) = ""
'    txtToDate(0) = ""
'    txtAmount(0) = ""
'    txtPayDate(0) = ""
'
'    If txtBillSNo.count > 1 Then
'       For iLoop = 1 To txtBillSNo.count - 1
'           Unload txtBillSNo(iLoop)
'           Unload txtFrDate(iLoop)
'           Unload txtToDate(iLoop)
'           Unload txtAmount(iLoop)
'           Unload txtPayDate(iLoop)
'           Unload lblAdd(iLoop)
'           Unload lblDelete(iLoop)
'       Next iLoop
'    End If
'    pctInner.Height = txtBillSNo(0).Height
'    VScrollBilling.Height = txtBillSNo(0).Height
'    pctInner.Top = 0
'
'
'End Function
Private Function doRemoveCntrl()
Dim iLoop As Integer

    txtBillSNo(0) = 1
    txtBillSupLoc(0) = ""
    txtFrDate(0) = ""
    txtToDate(0) = ""
    txtAmount(0) = ""
    txtPayDate(0) = ""
    dtprecd.Value = Date
   dtpretnd.Value = Date
   dtprecd.Value = Null
   dtpretnd.Value = Null
   hocerem = ""
    If txtBillSNo.count > 1 Then
       For iLoop = 1 To txtBillSNo.count - 1
           Unload txtBillSNo(iLoop)
           Unload txtBillSupLoc(iLoop)
           Unload imgHelpBillSupLoc(iLoop)
           Unload txtFrDate(iLoop)
           Unload txtToDate(iLoop)
           Unload txtAmount(iLoop)
           Unload txtPayDate(iLoop)
           Unload lblAdd(iLoop)
           Unload lblDelete(iLoop)
       Next iLoop
    End If
    pctInner.Height = txtBillSNo(0).Height
   ' VScrollBilling.Height = txtBillSNo(0).Height
    pctInner.Top = 0

End Function




Private Function doDeleteCntrl(Index As Integer)
Dim iLoop As Integer
    
    txtBillSNo(Index) = ""
    txtFrDate(Index) = ""
    txtToDate(Index) = ""
    txtAmount(Index) = ""
    txtPayDate(Index) = ""
    
    txtBillSNo(0) = 1
    If txtBillSNo.count > 1 Then
       For iLoop = Index To txtBillSNo.count - 2
           txtBillSNo(iLoop) = iLoop + 1
           txtFrDate(iLoop) = txtFrDate(iLoop + 1)
           txtToDate(iLoop) = txtToDate(iLoop + 1)
           txtAmount(iLoop) = txtAmount(iLoop + 1)
           txtPayDate(iLoop) = txtPayDate(iLoop + 1)
       Next iLoop
       pctInner.Height = pctInner.Height - txtBillSNo(0).Height
       If pctInner.Height < pctOuter.Height Then
          'VScrollBilling.Height = VScrollBilling.Height - txtBillSNo(0).Height
       End If
       
       On Error Resume Next
       iLoop = txtBillSNo.count - 1
       Unload txtBillSNo(iLoop)
       Unload txtFrDate(iLoop)
       Unload txtToDate(iLoop)
       Unload txtAmount(iLoop)
       Unload txtPayDate(iLoop)
       Unload lblAdd(iLoop)
       Unload lblDelete(iLoop)
    Else
      ' VScrollBilling.Height = txtBillSNo(0).Height
    End If
    pctInner.Top = 0


End Function

Private Sub lblLocAdd_Click(Index As Integer)
Dim dblAmount As Double
Dim iLoop As Integer
    If cboOLSR.ListIndex = 1 Then Exit Sub
    For iLoop = 0 To txtLoc.count - 1
        dblAmount = dblAmount + Val(txtAmt(iLoop))
    Next iLoop

    If dblAmount >= Val(txtContractValue) Then
       Call doMsgDisplay("ASSL9999", "Total Amount Cannot Be greater Than Contract Amount")
       Exit Sub
    End If
    Call doAddLocCtrls
End Sub

Private Sub lblLocDelete_Click(Index As Integer)
    If cboOLSR.ListIndex = 1 Then Exit Sub
    Call doDeleteLocCntrl(Index)
End Sub

Private Sub lblStar_Click(Index As Integer)

End Sub

Private Sub lblSunAdd_Click(Index As Integer)
Dim iLoop As Integer
Dim intMonthCount As Integer

    If Val(txtSunMonths(txtSunSrNo.count - 1)) = 0 Then
       Call doMsgDisplay("ASSL9999", "Enter No Of Months")
       If txtSunMonths(txtSunSrNo.count - 1).Enabled = True Then txtSunMonths(txtSunSrNo.count - 1).SetFocus
       Exit Sub
    End If

    For iLoop = 0 To txtSunSrNo.count - 1
        intMonthCount = intMonthCount + Val(txtSunMonths(iLoop))
    Next iLoop

    If intMonthCount >= Val(txtNoOfMonths) Then
       Call doMsgDisplay("ASSL9999", "Total Warranty Period Should Not Be Greater Than  " & Val(txtNoOfMonths))
       If txtSunMonths(txtSunSrNo.count - 1).Enabled = True Then txtSunMonths(txtSunSrNo.count - 1).SetFocus
       Exit Sub
    End If
    
    Call doAddSunCtrls
    If Trim(txtCntEndDate(txtSunSrNo.count - 2)) <> "" Then
       txtCntStDtlDate(txtSunSrNo.count - 1) = Format(DateAdd("d", 1, txtCntEndDate(txtSunSrNo.count - 2)), glblDateFormat)
    End If


End Sub

Private Function doAddSunCtrls()
Dim intIndx As Integer
intIndx = txtSunSrNo.count

VScrollSun.Container = pctSunOuter
If VScrollSun.Height + txtSunSrNo(0).Height >= pctSunOuter.Height Then
   VScrollSun.Height = pctSunOuter.Height
   VScrollSun.Visible = True
Else
   VScrollSun.Height = VScrollSun.Height + txtSunSrNo(0).Height
   VScrollSun.Visible = True
End If

Load txtSunSrNo(intIndx)
     txtSunSrNo(intIndx).Top = txtSunSrNo(intIndx - 1).Top + txtSunSrNo(intIndx - 1).Height
     txtSunSrNo(intIndx).Left = txtSunSrNo(intIndx - 1).Left
     txtSunSrNo(intIndx).Container = pctSunInner
     txtSunSrNo(intIndx).TabIndex = txtSunSrNo(intIndx - 1).TabIndex + 1
     txtSunSrNo(intIndx).Tag = ""
     txtSunSrNo(intIndx) = ""
     txtSunSrNo(intIndx).Visible = True

Load txtCntStDtlDate(intIndx)
     txtCntStDtlDate(intIndx).Top = txtCntStDtlDate(intIndx - 1).Top + txtCntStDtlDate(intIndx - 1).Height
     txtCntStDtlDate(intIndx).Left = txtCntStDtlDate(intIndx - 1).Left
     txtCntStDtlDate(intIndx).Container = pctSunInner
     txtCntStDtlDate(intIndx) = ""
     txtCntStDtlDate(intIndx).TabIndex = txtSunSrNo(intIndx).TabIndex + 1
     txtCntStDtlDate(intIndx).Visible = True
     
Load txtSunMonths(intIndx)
     txtSunMonths(intIndx).Top = txtSunMonths(intIndx - 1).Top + txtSunMonths(intIndx - 1).Height
     txtSunMonths(intIndx).Left = txtSunMonths(intIndx - 1).Left
     txtSunMonths(intIndx).Container = pctSunInner
     txtSunMonths(intIndx) = ""
     txtSunMonths(intIndx).TabIndex = txtCntStDtlDate(intIndx).TabIndex + 1
     txtSunMonths(intIndx).Visible = True

Load txtCntEndDate(intIndx)
     txtCntEndDate(intIndx).Top = txtCntEndDate(intIndx - 1).Top + txtCntEndDate(intIndx - 1).Height
     txtCntEndDate(intIndx).Left = txtCntEndDate(intIndx - 1).Left
     txtCntEndDate(intIndx).Container = pctSunInner
     txtCntEndDate(intIndx) = ""
     txtCntEndDate(intIndx).TabIndex = txtSunMonths(intIndx).TabIndex + 1
     txtCntEndDate(intIndx).Visible = True

Load txtServType(intIndx)
     txtServType(intIndx).Top = txtServType(intIndx - 1).Top + txtServType(intIndx - 1).Height
     txtServType(intIndx).Left = txtServType(intIndx - 1).Left
     txtServType(intIndx).Container = pctSunInner
     txtServType(intIndx) = ""
     txtServType(intIndx).TabIndex = txtCntEndDate(intIndx).TabIndex + 1
     txtServType(intIndx).Visible = True

Load imgHelpSevType(intIndx)
     imgHelpSevType(intIndx).Top = imgHelpSevType(intIndx - 1).Top + imgHelpSevType(intIndx - 1).Height
     imgHelpSevType(intIndx).Left = imgHelpSevType(intIndx - 1).Left
     imgHelpSevType(intIndx).Container = pctSunInner
     imgHelpSevType(intIndx).Visible = True
     
Load lblSunDelete(intIndx)
     lblSunDelete(intIndx).FontSize = 10
     lblSunDelete(intIndx).FontBold = True
     lblSunDelete(intIndx).Top = lblSunDelete(intIndx - 1).Top + txtSunSrNo(intIndx - 1).Height
     lblSunDelete(intIndx).Left = lblSunDelete(intIndx - 1).Left
     lblSunDelete(intIndx).Container = pctSunInner
     lblSunDelete(intIndx).Visible = True

Load lblSunAdd(intIndx)
     lblSunAdd(intIndx).FontSize = 10
     lblSunAdd(intIndx).FontBold = True
     lblSunAdd(intIndx).Top = lblSunAdd(intIndx - 1).Top + txtSunSrNo(intIndx - 1).Height
     lblSunAdd(intIndx).Left = lblSunAdd(intIndx - 1).Left
     lblSunAdd(intIndx).Container = pctSunInner
     lblSunAdd(intIndx).Visible = True
        
     txtSunSrNo(0) = 1
     txtSunSrNo(intIndx) = intIndx + 1
     pctSunInner.Height = txtSunSrNo(intIndx).Top + txtSunSrNo(intIndx).Height

If pctSunInner.Height > pctSunOuter.Height Then
   VScrollSun.Max = pctSunInner.Height - pctSunOuter.Height
End If
End Function

Private Sub lblSunDelete_Click(Index As Integer)
    Call doDelCntrl(Index)
End Sub

Private Function doDelCntrl(Index As Integer)
Dim dtEndMonth As Date
Dim iLoop As Integer
    
     txtSunSrNo(Index) = ""
     txtServType(Index) = ""
'     txtCntStDtlDate(index) = ""
     txtSunMonths(Index) = ""
     txtCntEndDate(Index) = ""
     txtSunSrNo(0) = 1
     
     If txtSunSrNo.count > 1 Then
        For iLoop = Index To txtSunSrNo.count - 2
            txtSunSrNo(iLoop) = iLoop + 1
            txtServType(iLoop) = txtServType(iLoop + 1)
'            txtCntStDtlDate(iLoop) = txtCntStDtlDate(iLoop + 1)
            txtSunMonths(iLoop) = txtSunMonths(iLoop + 1)
'            txtWarrEndDate(iLoop) = txtWarrEndDate(iLoop + 1)
            If Trim(txtCntStDtlDate(iLoop)) <> "" Then
               dtEndMonth = DateAdd("m", Val(txtSunMonths(iLoop)), txtCntStDtlDate(iLoop))
               dtEndMonth = DateAdd("d", -1, dtEndMonth)
               txtCntEndDate(iLoop) = Format(dtEndMonth, glblDateFormat)
            End If

        Next iLoop
        pctSunInner.Height = pctSunInner.Height - txtSunSrNo(0).Height
        If pctSunInner.Height < pctSunOuter.Height Then
           VScrollSun.Height = VScrollSun.Height - txtSunSrNo(0).Height
        End If
    
        On Error Resume Next
         
        iLoop = txtSunSrNo.count - 1
        Unload txtSunSrNo(iLoop)
        Unload txtServType(iLoop)
        Unload txtCntStDtlDate(iLoop)
        Unload txtSunMonths(iLoop)
        Unload txtCntEndDate(iLoop)
        Unload imgHelpSevType(iLoop)
        Unload lblSunAdd(iLoop)
        Unload lblSunDelete(iLoop)
    
     Else
        VScrollSun.Height = txtSunSrNo(0).Height
     End If
     pctSunInner.Top = 0


End Function



Private Sub lstCommon_Click()
    If lstCommon.SelectedItem Is Nothing Then Exit Sub
    optNew.Value = 0
    txtCustomerName = lstCommon.SelectedItem
    txtDept = lstCommon.SelectedItem.SubItems(1)
    txtArea = lstCommon.SelectedItem.SubItems(2)
    
    lblCustName.Tag = lstCommon.SelectedItem.SubItems(3)
    lblDept.Tag = lstCommon.SelectedItem.SubItems(4)
    lblArea.Tag = lstCommon.SelectedItem.SubItems(5)
    
'    msfEntryDtl.Rows = 1
'    msfDisplayDtl.Rows = 1
    txtConNo = ""
    optNew.Value = 1
    
End Sub

Private Sub lstCommon_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
   ' When a ColumnHeader object is clicked, the ListView control is
   ' sorted by the subitems of that column.
   ' Set the SortKey to the Index of the ColumnHeader - 1
   lstCommon.SortKey = ColumnHeader.Index - 1
   ' Set Sorted to True to sort the list.
   lstCommon.Sorted = True

End Sub

Private Sub lstCommon_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
       Call lstCommon_Click
       If txtCustomerName.Enabled = True Then txtCustomerName.SetFocus
    End If
End Sub

Private Sub lvwAmc_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
    ' When a ColumnHeader object is clicked, the ListView control is
   ' sorted by the subitems of that column.
   ' Set the SortKey to the Index of the ColumnHeader - 1
   lvwAmc.SortKey = ColumnHeader.Index - 1
   ' Set Sorted to True to sort the list.
   lvwAmc.Sorted = True
End Sub

Private Sub lvwAmc_DblClick()
    Call cmdAction_Click(3)
End Sub

Private Sub msfDisplayDtl_DblClick()
Dim introw As Integer
Dim iLoop As Integer
    introw = msfDisplayDtl.row
    
    If msfDisplayDtl.Col = 0 And msfDisplayDtl.row > 0 Then
       If msfDisplayDtl.TextMatrix(introw, 18) = "CON" Then
          Call doMsgDisplay("ASSL4006")
          Exit Sub
       ElseIf msfDisplayDtl.TextMatrix(introw, 18) = "CAN" Then
          Call doMsgDisplay("ASSL9999", "Cancelled Record... Cannot Be Converted")
          Exit Sub
       End If
    
       For iLoop = 1 To msfEntryDtl.Rows - 1
           If msfDisplayDtl.TextMatrix(introw, 2) = msfEntryDtl.TextMatrix(iLoop, 1) And msfDisplayDtl.TextMatrix(introw, 3) = msfEntryDtl.TextMatrix(iLoop, 19) Then
              Call doMsgDisplay("ASSL4005")
              Exit Sub
           End If
       Next iLoop
       Call doAssignFlex
    End If
    
End Sub

Private Function doAssignFlex()
Dim strTypeFlag As String
Dim strRenFlag As String
Dim introw As Integer
Dim iLoop As Integer

If optNew = True Then
   strTypeFlag = "New"
   strRenFlag = "N"
ElseIf optW2A = True Then
   strTypeFlag = "W2S"
   strRenFlag = "R"
ElseIf optA2A = True Then
   strTypeFlag = "S2S"
   strRenFlag = "R"
End If

introw = msfEntryDtl.Rows
iLoop = msfDisplayDtl.row
   
    With msfEntryDtl
         
         .Rows = msfEntryDtl.Rows + 1
         .TextMatrix(introw, 0) = iLoop
         .TextMatrix(introw, 1) = msfDisplayDtl.TextMatrix(iLoop, 2) '  Conversion Record Id
         .TextMatrix(introw, 2) = ""
         .TextMatrix(introw, 3) = strTypeFlag
         If UCase(msfDisplayDtl.TextMatrix(iLoop, 16)) = "TPM" Then
            .TextMatrix(introw, 4) = "AMC"
         Else
            .TextMatrix(introw, 4) = msfDisplayDtl.TextMatrix(iLoop, 16)
         End If
         .TextMatrix(introw, 5) = msfDisplayDtl.TextMatrix(iLoop, 17)
         .TextMatrix(introw, 6) = msfDisplayDtl.TextMatrix(iLoop, 5)
         .TextMatrix(introw, 7) = msfDisplayDtl.TextMatrix(iLoop, 6)
         .TextMatrix(introw, 8) = msfDisplayDtl.TextMatrix(iLoop, 7)
         .TextMatrix(introw, 9) = msfDisplayDtl.TextMatrix(iLoop, 8)
         
         .TextMatrix(introw, 10) = msfDisplayDtl.TextMatrix(iLoop, 9)
         .TextMatrix(introw, 11) = msfDisplayDtl.TextMatrix(iLoop, 10)
         .TextMatrix(introw, 12) = msfDisplayDtl.TextMatrix(iLoop, 11)
         .TextMatrix(introw, 13) = strRenFlag
         .TextMatrix(introw, 14) = msfDisplayDtl.TextMatrix(iLoop, 12)
         .TextMatrix(introw, 15) = msfDisplayDtl.TextMatrix(iLoop, 13)
         .TextMatrix(introw, 16) = msfDisplayDtl.TextMatrix(iLoop, 4)
         .TextMatrix(introw, 17) = msfDisplayDtl.TextMatrix(iLoop, 14)
         .TextMatrix(introw, 18) = msfDisplayDtl.TextMatrix(iLoop, 15)
         .TextMatrix(introw, 19) = msfDisplayDtl.TextMatrix(iLoop, 3)  'Con SrNo
         .TextMatrix(introw, 21) = msfDisplayDtl.TextMatrix(iLoop, 19)  'Host Id
                  
         ''''''''
         If strTypeFlag = "W2S" Then
            .TextMatrix(introw, 22) = txtOrgLoc 'bill loc
            .TextMatrix(introw, 23) = lblOrgLoc.Tag 'bill loc code
            .TextMatrix(introw, 27) = 0
         Else
            .TextMatrix(introw, 22) = msfDisplayDtl.TextMatrix(iLoop, 20) 'bill loc
            .TextMatrix(introw, 23) = msfDisplayDtl.TextMatrix(iLoop, 21) 'bill loc code
            .TextMatrix(introw, 27) = msfDisplayDtl.TextMatrix(iLoop, 25) 'amc value
         End If
         .TextMatrix(introw, 24) = msfDisplayDtl.TextMatrix(iLoop, 22) 'no of eng
         .TextMatrix(introw, 25) = msfDisplayDtl.TextMatrix(iLoop, 23) 'site name
         .TextMatrix(introw, 26) = msfDisplayDtl.TextMatrix(iLoop, 24) 'skill set
         
         .TextMatrix(introw, 28) = msfDisplayDtl.TextMatrix(iLoop, 26) '
                 
         .row = .Rows - 1
         .Col = 2
'         Set msfEntryDtl.CellPicture = LoadPicture(App.Path & "\PIC\Help.bmp")
         Set msfEntryDtl.CellPicture = mdifrmCSMS.imlClaspAction.ListImages("HelpDtl").Picture
         
    End With
End Function

Private Sub msfEntryDtl_DblClick()
'MsgBox msfEntryDtl.Col

Dim ok_asset As String
ok_asset = ""
If msfEntryDtl.Col = 9 And msfEntryDtl.row > 0 Then
'MsgBox "row: " & msfEntryDtl.row
'MsgBox "col: " & msfEntryDtl.Col
ok_asset = MsgBox("Do you want to change the asset period?", vbYesNo + vbQuestion, "HO-CSMS")
If ok_asset = "6" Then
With msfEntryDtl
frm_asset_period.txt_cont.Text = txtAmcContractNumber.Text & " - " & txtCustomerName.Text
frm_asset_period.txt_conf.Text = .TextMatrix(.row, 8)
frm_asset_period.txt_model.Text = .TextMatrix(.row, 7)
frm_asset_period.txt_mno.Text = .TextMatrix(.row, 9)
frm_asset_period.txt_supp.Text = .TextMatrix(.row, 12)
frm_asset_period.txt_cust.Text = .TextMatrix(.row, 15)
frm_asset_period.dt_enddt.Value = Format(Now, "dd/MMM/yyyy")
frm_asset_period.dt_startdt.Value = Format(Now, "dd/MMM/yyyy")
If .TextMatrix(.row, 41) <> "" Then frm_asset_period.dt_enddt.Value = .TextMatrix(.row, 41)
If .TextMatrix(.row, 40) <> "" Then frm_asset_period.dt_startdt.Value = .TextMatrix(.row, 40)
frm_asset_period.txt_row.Text = .row
frm_asset_period.Show
End With
Exit Sub
End If
End If

    If msfEntryDtl.Col = 2 And msfEntryDtl.row > 0 Then
       'Call doLockfrm(Me)
       If UCase(msfEntryDtl.TextMatrix(msfEntryDtl.row, 6)) = "SUN" Then
            Call doAssignSunDtls
            fraSun.Visible = True
            fraSun.Enabled = True
       Else
        If UCase(msfEntryDtl.TextMatrix(msfEntryDtl.row, 6)) = "FMS" Then
       Call doAssignDtls
            fraModify.Visible = True
            'fraModify.Enabled = True
            Call do4fms
      Else
            Call doAssignDtls
            fraModify.Visible = True
            fraModify.Enabled = True
            
           End If
       End If
    End If
'    If strMode = "MODIFY" Then
'    If msfEntryDtl.Col = 4 And msfEntryDtl.row > 0 Then
'       If MsgBox("Do U Want To Delete The Record", vbQuestion + vbYesNo) = vbYes Then
'
'          Call doDelSunFlex(msfEntryDtl.TextMatrix(msfEntryDtl.row, 0))
'          Call doDeleteFlexCol(msfEntryDtl.row)
'          msfEntryDtl.Rows = msfEntryDtl.Rows + 1
'           msfEntryDtl.FixedRows = 1
'           msfEntryDtl.Rows = msfEntryDtl.Rows - 1
'       End If
'    End If
'    End If
End Sub
Private Function doAssignSunDtls()
Dim iLoop As Integer

    With msfEntryDtl
         iLoop = .row
         If Trim(.TextMatrix(iLoop, 4)) <> "" Then cboAMCTyp = .TextMatrix(iLoop, 4)
         txtProdCat = .TextMatrix(iLoop, 17)
         
         txtProdCat.Tag = .TextMatrix(iLoop, 0)
         
         txtPrdtType = .TextMatrix(iLoop, 5)
         txtPrdtMake = .TextMatrix(iLoop, 6)
         txtPrdtModel = .TextMatrix(iLoop, 7)
         txtPrdtConfig = .TextMatrix(iLoop, 8)
         txtMachineNo = .TextMatrix(iLoop, 9)
         qty = .TextMatrix(iLoop, 11)
'         txtOrginArea = .TextMatrix(iLoop, 10)
         txtSuppArea = .TextMatrix(iLoop, 12)
         txtCustrAdd = .TextMatrix(iLoop, 13)
         txtCustrArea = .TextMatrix(iLoop, 15)
         txtCustrDept = .TextMatrix(iLoop, 16)
         txtHostId = .TextMatrix(iLoop, 21)
         
         txtSunBillArea = .TextMatrix(iLoop, 22)
         lblSunBillArea.Tag = .TextMatrix(iLoop, 23)
         
         lblprdmodel.Tag = msfEntryDtl.TextMatrix(iLoop, 29)
         txtAMC = .TextMatrix(iLoop, 27)
         lblCustrArea.Tag = .TextMatrix(iLoop, 18)
         lblCustrDept.Tag = .TextMatrix(iLoop, 19)
         If .TextMatrix(iLoop, 30) = "GSD" Then
         Option5.Value = True
         Option6.Value = False
         ElseIf .TextMatrix(iLoop, 30) = "ESD" Then
         Option6.Value = True
         Option5.Value = False
         End If
         If .TextMatrix(iLoop, 31) = "Yes" Then
      Label18(2).Visible = True
      txt_oemvendor2.Visible = True
      txt_oemrefno2.Visible = True
       txt_oemhelpline2.Visible = True
       imgHelpOEMvend2.Visible = True
    ' cbo_backln2 = .TextMatrix(iLoop, 31)
    cbo_backln2.ListIndex = 0
     txt_oemvendor2 = .TextMatrix(iLoop, 32)
     txt_oemrefno2 = .TextMatrix(iLoop, 33)
     txt_oemhelpline2 = .TextMatrix(iLoop, 34)
     If Len(.TextMatrix(iLoop, 35)) = 0 Then
     'txt_enddt2 = dtpAmcEndDate
     Else
     txt_enddt2 = .TextMatrix(iLoop, 35)
     End If
     ElseIf .TextMatrix(iLoop, 31) = "No" Then
     'cbo_backln2 = .TextMatrix(iLoop, 31)
     cbo_backln2.ListIndex = 1
     Label18(2).Visible = False
      txt_oemvendor2.Visible = False
      txt_oemrefno2.Visible = False
       txt_oemhelpline2.Visible = False
       imgHelpOEMvend2.Visible = False
       txt_enddt2.Visible = False
     End If
         txtSunSrNo(0) = 1
         txtCntStDtlDate(0) = Format(dtpAmcStartDate, glblDateFormat)
       
         'cmb_resp2 = .TextMatrix(iLoop, 36)
    ' cmb_resl2 = .TextMatrix(iLoop, 37)
     If .TextMatrix(iLoop, 36) <> "" Then
     cmb_resp2 = .TextMatrix(iLoop, 36)
     Else
     cmb_resp2 = ""
     End If
     If .TextMatrix(iLoop, 37) <> "" Then
     cmb_resl2 = .TextMatrix(iLoop, 37)
     Else
     cmb_resl2 = ""
     End If
    
     'If cmb_sla.ListIndex = 0 Then strdtlslatype = "N"
''If cmb_sla.ListIndex = 1 Then strdtlslatype = "S"
'If cmb_sla.ListIndex = -1 Then strdtlslatype = ""
     ' Call doUserListadd(cboSlaType, "Std Agreement", "24X7 Agreement")
     If .TextMatrix(iLoop, 38) = "N" Then
     cmb_sla2 = "9X6"
     ElseIf .TextMatrix(iLoop, 38) = "S" Then
     cmb_sla2 = "24X7"
     ElseIf .TextMatrix(iLoop, 38) = "M" Then
     cmb_sla2 = "8X5"
     ElseIf .TextMatrix(iLoop, 38) = "O" Then
     cmb_sla2 = "8X6"
     ElseIf .TextMatrix(iLoop, 38) = "P" Then
     cmb_sla2 = "9X5"
     Else
     cmb_sla2.ListIndex = -1
     End If
     
     If Trim(.TextMatrix(iLoop, 39)) <> "" Then drp_chd2.Text = .TextMatrix(iLoop, 39) Else drp_chd2.ListIndex = 0
    End With
    
    If msfSundtls.Rows > 1 Then
       With msfEntryDtl
            For iLoop = 1 To msfSundtls.Rows - 1
                If msfEntryDtl.TextMatrix(.row, 0) = msfSundtls.TextMatrix(iLoop, 1) Then
                   Call doAddSunCtrls
                   txtSunSrNo(txtSunSrNo.count - 2) = txtSunSrNo.count - 1
                   txtServType(txtSunSrNo.count - 2) = msfSundtls.TextMatrix(iLoop, 6)
                   txtCntStDtlDate(txtSunSrNo.count - 2) = msfSundtls.TextMatrix(iLoop, 7)
                   txtSunMonths(txtSunSrNo.count - 2) = msfSundtls.TextMatrix(iLoop, 8)
                   txtCntEndDate(txtSunSrNo.count - 2) = msfSundtls.TextMatrix(iLoop, 9)
                End If
            Next iLoop
            Call doDelCntrl(txtSunSrNo.count - 1)
       End With
    End If
    
End Function

Private Function doDeleteFlexCol(introw As Integer)
Dim intDelRows As Integer
Dim intRows As Integer
Dim iLoop As Integer
intRows = msfEntryDtl.Rows
    
       If msfEntryDtl.TextMatrix(introw, 3) = "S2S" Or msfEntryDtl.TextMatrix(introw, 3) = "W2S" Then
          intDelRows = msfDelDtls.Rows
          msfDelDtls.Rows = msfDelDtls.Rows + 1
          msfDelDtls.TextMatrix(intDelRows, 0) = Val(msfEntryDtl.TextMatrix(introw, 1))
          msfDelDtls.TextMatrix(intDelRows, 1) = Val(msfEntryDtl.TextMatrix(introw, 19))
          msfDelDtls.TextMatrix(intDelRows, 2) = msfEntryDtl.TextMatrix(introw, 3)
       End If

'       If intRows > introw Then
'          With msfEntryDtl
'               For iLoop = introw To intRows - 2
'                    .TextMatrix(iLoop, 0) = .TextMatrix(iLoop + 1, 0)
'                    .TextMatrix(iLoop, 1) = .TextMatrix(iLoop + 1, 1)
'                    .TextMatrix(iLoop, 2) = .TextMatrix(iLoop + 1, 2)
'                    .TextMatrix(iLoop, 3) = .TextMatrix(iLoop + 1, 3)
'                    .TextMatrix(iLoop, 5) = .TextMatrix(iLoop + 1, 5)
'                    .TextMatrix(iLoop, 6) = .TextMatrix(iLoop + 1, 6)
'                    .TextMatrix(iLoop, 7) = .TextMatrix(iLoop + 1, 7)
'                    .TextMatrix(iLoop, 8) = .TextMatrix(iLoop + 1, 8)
'                    .TextMatrix(iLoop, 9) = .TextMatrix(iLoop + 1, 9)
'                    .TextMatrix(iLoop, 4) = .TextMatrix(iLoop + 1, 4)
'                    .TextMatrix(iLoop, 10) = .TextMatrix(iLoop + 1, 10)
'                    .TextMatrix(iLoop, 11) = .TextMatrix(iLoop + 1, 11)
'                    .TextMatrix(iLoop, 12) = .TextMatrix(iLoop + 1, 12)
'                    .TextMatrix(iLoop, 13) = .TextMatrix(iLoop + 1, 13)
'                    .TextMatrix(iLoop, 14) = .TextMatrix(iLoop + 1, 14)
'                    .TextMatrix(iLoop, 15) = .TextMatrix(iLoop + 1, 15)
'                    .TextMatrix(iLoop, 16) = .TextMatrix(iLoop + 1, 16)
'                    .TextMatrix(iLoop, 17) = .TextMatrix(iLoop + 1, 17)
'                    .TextMatrix(iLoop, 18) = .TextMatrix(iLoop + 1, 18)
'                    .TextMatrix(iLoop, 19) = .TextMatrix(iLoop + 1, 19)
'                    .TextMatrix(iLoop, 20) = .TextMatrix(iLoop + 1, 20)
'                    .TextMatrix(iLoop, 21) = .TextMatrix(iLoop + 1, 21)
'                    .TextMatrix(iLoop, 22) = .TextMatrix(iLoop + 1, 22)
'                    .TextMatrix(iLoop, 23) = .TextMatrix(iLoop + 1, 23)
'                    .TextMatrix(iLoop, 24) = .TextMatrix(iLoop + 1, 24)
'                    .TextMatrix(iLoop, 25) = .TextMatrix(iLoop + 1, 25)
'                    .TextMatrix(iLoop, 26) = .TextMatrix(iLoop + 1, 26)
'                    .TextMatrix(iLoop, 27) = .TextMatrix(iLoop + 1, 27)
'                    .TextMatrix(iLoop, 27) = .TextMatrix(iLoop + 1, 28)
'               Next iLoop
'           End With
'       End If
'       msfEntryDtl.Rows = msfEntryDtl.Rows - 1
'MsgBox msfEntryDtl.ro
'msfEntryDtl.RemoveItem (msfEntryDtl.row)
Dim i As Integer
For i = msfEntryDtl.row To msfEntryDtl.RowSel
msfEntryDtl.FixedRows = 0
msfEntryDtl.RemoveItem (i)
Next i

End Function

Private Sub optA2A_Click()
'    fraCtlDtl.Visible = False
'    fraGrdDtl.Visible = True
    Call doEnableSel(True)
    If cboType.ListIndex = 0 Then
       fraCtlDtl.Visible = False
       fraGrdDtl.Visible = True
    ElseIf cboType.ListIndex = 1 Then
       fraCtlDtl.Visible = True
       fraGrdDtl.Visible = False
    End If
    Call doLoadDate
    cboType.ListIndex = 0
    lblConNo.Caption = "Contract No"
    lblConDate.Caption = "Contract Date"
End Sub

Private Sub optNew_Click()
    fraCtlDtl.Visible = True
    fraGrdDtl.Visible = False
    Call doEnableSel(False)
End Sub

Private Function doEnableSel(blnFlag As Boolean)
    cboType.Enabled = blnFlag
    cboDate.Enabled = blnFlag
    txtConNo.Enabled = blnFlag
    imgHelpConNo.Enabled = blnFlag
End Function


Private Sub optW2A_Click()

    Call doEnableSel(True)
    If cboType.ListIndex = 0 Then
       fraCtlDtl.Visible = False
       fraGrdDtl.Visible = True
    ElseIf cboType.ListIndex = 1 Then
       fraCtlDtl.Visible = True
       fraGrdDtl.Visible = False
    End If
    
    Call doLoadDate
    cboType.ListIndex = 0
    lblConNo.Caption = "IC Number"
    lblConDate.Caption = "Installation Date"
    
End Sub

Private Function doLoadDate()
Dim adrsDate As New ADODB.Recordset
Dim strsql As String
    If optW2A = True Then
       strsql = " Select distinct a.D_InstallDate  From  Tbl_installation as a," & _
                " Tbl_installation_OldConfiguration as b  Where  a.n_recordid =b.n_recordid And " & _
                " a.T_CustCode ='" & lblCustName.Tag & "' And a.T_AreaCode ='" & lblArea.Tag & "' " & _
                " And a.T_DeptCode ='" & lblDept.Tag & "' And b.T_conflag='N'"
       
       Call doSqlSelect(strsql, adrsDate)
       Call doDataListAdd(adrsDate, cboDate, "D_InstallDate")
       
    ElseIf optA2A = True Then
       strsql = " Select distinct a.D_AMCContractDate From  " & _
                " Tbl_Amc_Header_ho as a,Tbl_Amc_Detail_Ho as b  Where  a.n_recordid =b.n_recordid And " & _
                " a.T_CustCode ='" & lblCustName.Tag & "' And a.T_AreaCode ='" & lblArea.Tag & "' " & _
                " And a.T_DeptCode ='" & lblDept.Tag & "' And b.T_conflag='N'"
       If strMode = "MODIFY" Then strsql = strsql & " AND  a.T_AMCContractNumber  <> '" & Trim(txtAmcContractNumber) & "'"
     
       Call doSqlSelect(strsql, adrsDate)
       Call doDataListAdd(adrsDate, cboDate, "D_AMCContractDate")
   End If

Set adrsDate = Nothing
End Function

Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
frmdeliverables.Show
End Sub

Private Sub txtAddress_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtAMC_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtAMC_KeyPress(KeyAscii As Integer)
    Call doNumControl(KeyAscii, txtAMC)
End Sub

Private Sub txtAmcContractNumber_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtAMCVal_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtAMCVal_KeyPress(KeyAscii As Integer)
    Call doNumControl(KeyAscii, txtAMCVal)
End Sub

Private Sub txtAmcValue_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtAmcValue_KeyPress(KeyAscii As Integer)
    Call doNumControl(KeyAscii, txtAmcValue)
End Sub

Private Sub txtAmount_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtAmount_KeyPress(Index As Integer, KeyAscii As Integer)
    Call doNumControl(KeyAscii, txtAmount(Index))
End Sub

Private Sub txtAmount_LostFocus(Index As Integer)
Dim dblAmount As Double
Dim iLoop As Integer
    For iLoop = 0 To txtBillSNo.count - 1
        dblAmount = dblAmount + Val(txtAmount(iLoop))
    Next iLoop
    If dblAmount > Val(txtContractValue) Then
       Call doMsgDisplay("ASSL9999", "Maximum Amount Accepted is Rs. " & Val(txtContractValue))
       If txtAmount(Index).Enabled = True Then txtAmount(Index).SetFocus
    End If
End Sub

Private Sub txtAmt_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtAmt_KeyPress(Index As Integer, KeyAscii As Integer)
'    If cboOLSR.ListIndex = 1 Then KeyAscii = 0
    If Trim(txtBillValue) = "" Then
       Call doMsgDisplay("ASSL9999", "Enter Billing Value")
       KeyAscii = 0
       Exit Sub
    End If
    Call doNumControl(KeyAscii, txtAmt(Index))
End Sub

Private Sub txtAmt_LostFocus(Index As Integer)
''Dim dblAmount As Double
''Dim iLoop As Integer
''    For iLoop = 0 To txtLoc.count - 1
''        dblAmount = dblAmount + Val(txtAmt(iLoop))
''    Next iLoop
''
''    If dblAmount > Val(txtContractValue) Then
''       Call doMsgDisplay("ASSL9999", "Total Amount Cannot Be greater Than Contract Amount")
''       If txtAmt(txtAmt.count - 1).Enabled = True Then txtAmt(txtAmt.count - 1).SetFocus
''    End If

End Sub

Private Sub txtArea_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtBillingArea_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtBillingArea_Validate(Cancel As Boolean)
    If Trim(txtBillingArea) <> "" Then Call doSelBillingArea(False)
End Sub

'Private Sub txtBillingLocation_KeyDown(KeyCode As Integer, Shift As Integer)
'    Call doCtrlKdn(KeyCode, Shift)
'End Sub

'Private Sub txtBillingLocation_Validate(Cancel As Boolean)
    'If Trim(txtBillingLocation) <> "" Then Call doSelBillingLocation(False)
'End Sub

Private Sub txtBillLoc_KeyPress(Index As Integer, KeyAscii As Integer)
    If cboOLSR.ListIndex = 1 Then KeyAscii = 0
    If Trim(txtBillValue) = "" Then
       Call doMsgDisplay("ASSL9999", "Enter Billing Value")
       KeyAscii = 0
       Exit Sub
    End If

End Sub

Private Sub txtBillLoc_Validate(Index As Integer, Cancel As Boolean)
    If Trim(txtBillLoc(Index)) <> "" Then Call doSelBilLocation(False, txtBillLoc(Index), Index)
End Sub

Private Sub txtBillSNo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtBillValue_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtBillValue_KeyPress(KeyAscii As Integer)
    If Val(txtContractValue) = 0 Then
       Call doMsgDisplay("ASSL9999", "Enter Proper Contract Value")
       KeyAscii = 0
       If txtContractValue.Enabled = True Then txtContractValue.SetFocus
       Exit Sub
    ElseIf cboOLSR = "" Then
       Call doMsgDisplay("ASSL9999", "Select The OLSR Flag")
       KeyAscii = 0
       If cboOLSR.Enabled = True Then cboOLSR.SetFocus
       Exit Sub
    End If
    If KeyAscii <> 13 Then txtNoOfMonths = ""
    Call doNumControl(KeyAscii, txtBillValue)
End Sub

Private Sub txtBillValue_LostFocus()
    If txtContractValue <> "" Then
       If Val(txtBillValue) > Val(txtContractValue) Then
          Call doMsgDisplay("ASSL9999", "Bill Value Cannot Be greater Than Contract Amount")
          If txtBillValue.Enabled = True Then txtBillValue.SetFocus
          Exit Sub
       End If
    End If
    
    If cboOLSR.ListIndex = 1 And Val(txtBillValue) <> Val(txtContractValue) Then
       Call doMsgDisplay("ASSL9999", "Billing Value should Be equal To Contract Amount")
       If txtBillValue.Enabled = True Then txtBillValue.SetFocus
       Exit Sub
    End If
End Sub

Private Sub txtCntEndDate_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCntStDtlDate_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtConfig_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtConfiguration_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtConNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtConNo_KeyPress(KeyAscii As Integer)
    msfDisplayDtl.Rows = 1
End Sub

Private Sub txtConNo_Validate(Cancel As Boolean)
     msfDisplayDtl.Rows = 1
     If Trim(txtConNo) <> "" Then Call doSelConNo(False)
End Sub

Private Sub txtContractValue_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtContractValue_KeyPress(KeyAscii As Integer)
'    If KeyAscii <> 13 Then txtNoOfMonths = ""
    Call doNumControl(KeyAscii, txtContractValue)
    Call doRemoveCntrl
    blnValidateFlag = False
End Sub

Private Sub txtContractValue_LostFocus()
    If Val(txtContractValue) = 0 And Trim(txtContractValue) <> "" Then
       Call doMsgDisplay("ASSL9999", "Enter Proper Contract Value")
       If txtContractValue.Enabled = True Then txtContractValue.SetFocus
       Exit Sub
    End If
    If cboOLSR.ListIndex = 1 Then txtBillValue = txtContractValue
    
    If txtBillValue <> "" Then
       If Val(txtBillValue) > Val(txtContractValue) Then
          Call doMsgDisplay("ASSL9999", "Contract Value Cannot Be Less Than Billing Amount")
          If txtContractValue.Enabled = True Then txtContractValue.SetFocus
          Exit Sub
       End If
    End If
    
    If Val(txtBillValue) > 0 And Trim(txtPayMode) <> "" And Val(txtNoOfMonths) > 0 Then
        If doValidateMonth = False Then
           If txtNoOfMonths.Enabled = True Then txtNoOfMonths.SetFocus
           Exit Sub
        End If
        blnValidateFlag = True
    End If
End Sub

Private Sub txtCstArea_KeyDown(KeyCode As Integer, Shift As Integer)
If Trim(txtSupArea.Text) = "" Then
MsgBox "Please Select Supporting Area!", vbInformation, "HO"
txtSupArea.SetFocus
Exit Sub
End If
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCstArea_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 Then lblCstArea.Tag = ""
End Sub

Private Sub txtCstArea_Validate(Cancel As Boolean)
    If Trim(txtCstArea) <> "" Then Call doSelArea(False, txtCstArea, txtSupArea)
End Sub

Private Sub txtCstDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
    If KeyCode <> 13 Then lblCstDept.Tag = ""
End Sub

Private Sub txtCstDept_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 Then lblCstDept.Tag = ""
End Sub

Private Sub txtCstDept_Validate(Cancel As Boolean)
    If Trim(txtCstDept) <> "" Then Call doSelDept(False, txtCstDept)
End Sub

Private Sub txtCustAdd_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustArea_Change()
txtcustaddr = ""
End Sub

Private Sub txtCustArea_KeyDown(KeyCode As Integer, Shift As Integer)
If Trim(txtSupLoc.Text) = "" Then
MsgBox "Please Select Supporting Area!", vbInformation, "HO"
txtSupLoc.SetFocus
Exit Sub
End If
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustArea_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 Then lblCustArea.Tag = ""
End Sub

Private Sub txtCustArea_Validate(Cancel As Boolean)
    If Trim(txtCustArea) <> "" Then Call doSelArea(False, txtCustArea, txtSupLoc)
End Sub

Private Sub txtCustDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustDept_KeyPress(KeyAscii As Integer)
 If KeyAscii <> 13 Then lblCustDept.Tag = ""
End Sub

Private Sub txtCustDept_Validate(Cancel As Boolean)
    If Trim(txtCustDept) <> "" Then Call doSelDept(False, txtCustDept)
End Sub

Private Sub txtCustomer_Validate(Index As Integer, Cancel As Boolean)
    If Index = 1 And IsDate(txtCustomer(1)) = False And Trim(txtCustomer(1)) <> "" Then
       Call doMsgDisplay("ASSL4004")
       Cancel = True
    End If
    txtCustomer(1) = Format(txtCustomer(1), glblDateFormat)
End Sub

Private Sub txtCustomerName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustrAdd_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustrArea_KeyDown(KeyCode As Integer, Shift As Integer)
If Trim(txtSuppArea.Text) = "" Then
MsgBox "Please Select Supporting Area!", vbInformation, "HO"
txtSuppArea.SetFocus
Exit Sub
End If
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustrArea_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 Then lblCustrArea.Tag = ""
End Sub

Private Sub txtCustrArea_Validate(Cancel As Boolean)
    If Trim(txtCustrArea) <> "" Then Call doSelArea(False, txtCustrArea, txtSuppArea)
End Sub

Private Sub txtCustrDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustrDept_KeyPress(KeyAscii As Integer)
If KeyAscii <> 13 Then lblCustrDept.Tag = ""
End Sub

Private Sub txtCustrDept_Validate(Cancel As Boolean)
    If Trim(txtCustrDept) <> "" Then Call doSelDept(False, txtCustrDept)
End Sub

Private Sub txtDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtFrDate_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtHostId_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtLoc_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtLoc_KeyPress(Index As Integer, KeyAscii As Integer)
    If cboOLSR.ListIndex = 1 Then KeyAscii = 0
    If Trim(txtBillValue) = "" Then
       Call doMsgDisplay("ASSL9999", "Enter Billing Value")
       KeyAscii = 0
       Exit Sub
    End If
    
End Sub

Private Sub txtLoc_Validate(Index As Integer, Cancel As Boolean)
   If Trim(txtLoc(Index)) <> "" Then Call doSelBilLocation(False, txtLoc(Index), Index)
End Sub

Private Sub txtLocNo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtMachineNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtMacNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtmcno_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtNoEng_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtNoEng_KeyPress(KeyAscii As Integer)
   ' Call doMonthNumControl(KeyAscii, txtNoEng)
End Sub

Private Sub txtNoEngineers_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtNoOfMonths_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtNoOfMonths_KeyPress(KeyAscii As Integer)
    If Trim(txtPayMode) = "" Then
       Call doMsgDisplay("ASSL2010", "Mode Of Payment")
       KeyAscii = 0
       Exit Sub
    End If
    
'    If Val(txtContractValue) = 0 Then
'       Call doMsgDisplay("ASSL9999", "Enter Proper Contract Value")
'       KeyAscii = 0
'       Exit Sub
'    End If

    If txtBillValue = "" Then
       Call doMsgDisplay("ASSL9999", "Enter Billing Value")
       KeyAscii = 0
       Exit Sub
    End If
    
    Call doMonthNumControl(KeyAscii, txtNoOfMonths)
    Call doRemoveCntrl
    blnValidateFlag = False
End Sub

Private Sub txtNoOfMonths_LostFocus()
Dim dtEndMonth As Date
    If doValidateMonth = False Then
       If txtNoOfMonths.Enabled = True Then txtNoOfMonths.SetFocus
       Exit Sub
    End If
    dtEndMonth = DateAdd("m", Val(txtNoOfMonths), dtpAmcStartDate)
    dtEndMonth = DateAdd("d", -1, dtEndMonth)
    dtpAmcEndDate = dtEndMonth
    blnValidateFlag = True
    txtBillSNo(0) = 1
End Sub

Private Sub txtNoOfMonths_Validate(Cancel As Boolean)
'     If doValidateMonth = False Then Cancel = True
'     dtpAmcEndDate = DateAdd("m", Val(txtNoOfMonths), dtpAmcStartDate)
End Sub

Private Function doValidateMonth() As Boolean
Dim strPayMode As String
Dim intMonth As Integer
Dim intCount As Integer
Dim iLoop As Integer
Dim intPayDuration As Integer
Dim dtBiilDate As Date
Dim dtToDate As Date


dtBiilDate = dtpAmcStartDate

If Val(txtContractValue) > 0 Then
   intMonth = Val(txtNoOfMonths)
   strPayMode = Mid(txtPayMode, 1, 2)
   If strPayMode = "QB" Or strPayMode = "QE" Then
      intPayDuration = 3
      If Val(intMonth) Mod 3 > 0 Then
         doValidateMonth = False
         Call doMsgDisplay("ASSL9999", "No OF Months Should Be Multiple Of 3")
         Exit Function
      Else
         intCount = intMonth / 3
      End If
   ElseIf strPayMode = "HB" Or strPayMode = "HE" Then
      intPayDuration = 6
      If Val(intMonth) Mod 6 > 0 Then
         doValidateMonth = False
         Call doMsgDisplay("ASSL9999", "No OF Months Should Be Multiple Of 6")
         Exit Function
      Else
         intCount = intMonth / 6
      End If
   ElseIf strPayMode = "YB" Then
      intPayDuration = 12
      If Val(intMonth) Mod 12 > 0 Then
         doValidateMonth = False
         Call doMsgDisplay("ASSL9999", "No OF Months Should Be Multiple Of 12")
         Exit Function
      Else
         intCount = intMonth / 12
      End If
      
   ElseIf strPayMode = "MB" Or strPayMode = "ME" Then
      intPayDuration = 1
      intCount = intMonth
   End If

End If
If strPayMode = "PP" Then
   Call doLockCntrls(0, False)
   txtFrDate(0) = Format(dtBiilDate, glblDateFormat)
   
ElseIf blnValidateFlag = False Then
   If Val(txtBillValue) > 0 Then
      For iLoop = 0 To intCount - 1
          If iLoop > 0 Then Call doAddCtrls
          txtFrDate(iLoop) = Format(dtBiilDate, glblDateFormat)
          dtToDate = DateAdd("m", intPayDuration, dtBiilDate)
          dtToDate = DateAdd("d", -1, dtToDate)
          txtToDate(iLoop) = Format(dtToDate, glblDateFormat)
          txtAmount(iLoop) = Format(Val(txtBillValue) / intCount, "00.00")
          If Mid(strPayMode, 2, 1) = "B" Then
             txtPayDate(iLoop) = Format(dtBiilDate, glblDateFormat)
          ElseIf Mid(strPayMode, 2, 1) = "E" Then
             txtPayDate(iLoop) = Format(dtToDate, glblDateFormat)
          End If
          dtBiilDate = DateAdd("m", intPayDuration, dtBiilDate)
           
          Call doLockCntrls(iLoop, True)
            
      Next iLoop
   End If
End If
doValidateMonth = True
End Function

Private Function doLockCntrls(Index As Integer, blnFlag As Boolean)
'    txtFrDate(Index).Locked = blnFlag
    txtToDate(Index).Locked = blnFlag
    txtAmount(Index).Locked = blnFlag
    txtPayDate(Index).Locked = blnFlag
End Function

'Private Sub txtorgArea_KeyDown(KeyCode As Integer, Shift As Integer)
'    Call doCtrlKdn(KeyCode, Shift)
'End Sub

'Private Sub txtorgArea_Validate(Cancel As Boolean)
'    If Trim(txtorgArea) <> "" Then Call doSelLocation(False, txtorgArea)
'End Sub

'Private Sub txtOrginArea_KeyDown(KeyCode As Integer, Shift As Integer)
'    Call doCtrlKdn(KeyCode, Shift)
'End Sub

'Private Sub txtOrginArea_Validate(Cancel As Boolean)
'    If Trim(txtOrginArea) <> "" Then Call doSelLocation(False, txtOrginArea)
'End Sub

Private Sub txtOrgLoc_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtOrgLoc_Validate(Cancel As Boolean)
    If Trim(txtOrgLoc) <> "" Then Call doSellocation(False, txtOrgLoc)
End Sub

Private Sub txtPayDate_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtPayDate_LostFocus(Index As Integer)
    If Trim(txtPayDate(Index)) <> "" Then
       If IsDate(Trim(txtPayDate(Index))) = False Then
          Call doMsgDisplay("ASSL4004")
          If txtPayDate(Index).Enabled = True Then txtPayDate(Index).SetFocus
          Exit Sub
       End If
       If doDateValidate(txtPayDate(Index), txtToDate(Index)) Then
          Call doMsgDisplay("ASSL2021", "Payment Date ", " To Date")
          If txtPayDate(Index).Enabled = True Then txtPayDate(Index).SetFocus
          Exit Sub
       End If

       If doDateValidate(txtFrDate(Index), txtPayDate(Index)) Then
          Call doMsgDisplay("ASSL2022", "Payment Date ", " From Date")
          If txtPayDate(Index).Enabled = True Then txtPayDate(Index).SetFocus
          Exit Sub
       End If
    End If
    txtPayDate(Index) = Format(txtPayDate(Index), glblDateFormat)
End Sub

Private Sub txtPayMode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtPayMode_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 Then
       txtNoOfMonths = ""
       Call doRemoveCntrl
    End If
End Sub

Private Sub txtPayMode_Validate(Cancel As Boolean)
    If Trim(txtPayMode) <> "" Then Call doSelPayMode(False)
End Sub

Private Sub dtpPODate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtPOReference_KeyDown(KeyCode As Integer, Shift As Integer)
      Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtPrdMak_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
    If KeyCode = 46 Then txtPrdMdl = ""
End Sub

Private Sub txtPrdMak_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 Then txtPrdMdl = ""
End Sub

Private Sub txtPrdMak_Validate(Cancel As Boolean)
    If Trim(txtPrdMak) <> "" Then Call doSelMake(False, txtPrdMak)
End Sub

Private Sub txtPrdMake_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
    If KeyCode = 46 Then txtPrdModel = ""
End Sub

Private Sub txtPrdMake_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 Then txtPrdModel = ""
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

Private Sub txtPrdtConfig_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtPrdtMake_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtPrdtModel_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtPrdtModel_Validate(Cancel As Boolean)
    If Trim(txtPrdtModel) <> "" Then Call doSelSunModel(False)
End Sub

Private Sub txtPrdtType_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtPrdtType_Validate(Cancel As Boolean)
    If Trim(txtPrdtType) <> "" Then Call doSelSunType(False)
End Sub

Private Sub txtPrdTyp_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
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

Private Sub txtProdCat_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtQty_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtQty_KeyPress(KeyAscii As Integer)
    'Call doMonthNumControl(KeyAscii, txtQty)
End Sub

Private Sub txtsearch_Change()
    Call doSelCustomer
End Sub

Private Sub txtSearch_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then lstCommon.SetFocus
End Sub

Private Sub txtServType_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtServType_Validate(Index As Integer, Cancel As Boolean)
    If Trim(txtServType(Index)) <> "" Then Call doSelSerType(False, Index)
End Sub

'Private Sub txtSiteName_KeyDown(KeyCode As Integer, Shift As Integer)
'    Call doCtrlKdn(KeyCode, Shift)
'End Sub

Private Sub txtSitName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub


Private Sub txtSkill_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

'Private Sub txtSkillSet_KeyDown(KeyCode As Integer, Shift As Integer)
'    Call doCtrlKdn(KeyCode, Shift)
'End Sub

Private Sub txtSlaRemarks_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSpecialCommitment_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSunBillArea_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSunBillArea_Validate(Cancel As Boolean)
    If Trim(txtSunBillArea) <> "" Then Call doSelSunBillLocation(False)
End Sub

Private Sub txtsunmonths_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtsunmonths_KeyPress(Index As Integer, KeyAscii As Integer)
Dim iLoop As Integer

    Call doMonthNumControl(KeyAscii, txtSunMonths(Index))
    If Index < txtSunSrNo.count - 1 Then
       For iLoop = Index + 1 To txtSunSrNo.count - 1
           Call doDelCntrl(Index + 1)
       Next iLoop
    End If
End Sub

Private Sub txtsunmonths_LostFocus(Index As Integer)
Dim intMonthCount As Integer
Dim iLoop As Integer
Dim dtEndMonth As Date
        
    For iLoop = 0 To txtSunSrNo.count - 1
        intMonthCount = intMonthCount + Val(txtSunMonths(iLoop))
    Next iLoop
    
    If Val(txtSunMonths(Index)) > 0 Then
       If intMonthCount > Val(txtNoOfMonths) Then
          Call doMsgDisplay("ASSL9999", "Total Warranty Period Should Not Be Greater Than  " & Val(txtNoOfMonths))
          If txtSunMonths(txtSunSrNo.count - 1).Enabled = True Then txtSunMonths(txtSunSrNo.count - 1).SetFocus
          Exit Sub
       End If
       If Trim(txtCntStDtlDate(Index)) <> "" Then
          dtEndMonth = DateAdd("m", Val(txtSunMonths(Index)), txtCntStDtlDate(Index))
          dtEndMonth = DateAdd("d", -1, dtEndMonth)
          txtCntEndDate(Index) = Format(dtEndMonth, glblDateFormat)
       End If
    End If
End Sub

Private Sub txtSunSrNo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSupArea_KeyDown(KeyCode As Integer, Shift As Integer)
txtCstArea = ""
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSupArea_Validate(Cancel As Boolean)
    If Trim(txtSupArea) <> "" Then Call doSellocation(False, txtSupArea)
End Sub

Private Sub txtSupLoc_KeyDown(KeyCode As Integer, Shift As Integer)
txtCustArea = ""
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSupLoc_Validate(Cancel As Boolean)
    If Trim(txtSupLoc) <> "" Then Call doSellocation(False, txtSupLoc)
End Sub

Private Sub VsScroll()
'If VScrollBilling.Visible Then
'   VScrollBilling.SmallChange = txtBillSNo(0).Height
'   If pctInner.Height > pctOuter.Height Then
'      pctInner.Top = -VScrollBilling.Value
'   End If
'End If
End Sub

Private Sub txtSuppArea_KeyDown(KeyCode As Integer, Shift As Integer)
txtCustrArea.Text = ""
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSuppArea_Validate(Cancel As Boolean)
    If Trim(txtSuppArea) <> "" Then Call doSellocation(False, txtSuppArea)
End Sub

Private Sub txtTodate_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtToDate_LostFocus(Index As Integer)
    If Trim(txtToDate(Index)) <> "" Then
       If IsDate(Trim(txtToDate(Index))) = False Then
          Call doMsgDisplay("ASSL4004")
          If txtToDate(Index).Enabled = True Then txtToDate(Index).SetFocus
          Exit Sub
       End If
       If doDateValidate(txtToDate(Index), dtpAmcEndDate) Then
          Call doMsgDisplay("ASSL2021", "To Date ", " Expiry Date")
          If txtToDate(Index).Enabled = True Then txtToDate(Index).SetFocus
          Exit Sub
       End If
        
       If doDateValidate(txtFrDate(Index), txtToDate(Index)) Then
          Call doMsgDisplay("ASSL2021", "To Date ", " From Date")
          If txtToDate(Index).Enabled = True Then txtToDate(Index).SetFocus
          Exit Sub
       End If
       txtToDate(Index) = Format(txtToDate(Index), glblDateFormat)
    End If
    
End Sub

Private Sub VScrollBilling_Change()
    Call VsScroll
End Sub

Private Sub VScrollBilling_Scroll()
    Call VsScroll
End Sub
Private Sub cmdGo_Click(Index As Integer)
    If Trim(txtCustomer(1)) <> "" And IsDate(txtCustomer(1)) = False Then
       Call doMsgDisplay("ASSL4004")
       Exit Sub
    End If
    Select Case Index
           Case 0
                Call doLoadData
           Case 1
               txtCustomer(0) = ""
               txtCustomer(1) = ""
               txtCustomer(2) = ""
               txtCustomer(3) = ""
               txtCustomer(4) = ""
               If txtCustomer(0).Enabled Then txtCustomer(0).SetFocus
    End Select
End Sub

Private Sub txtCustomer_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    
    If KeyCode = vbKeyReturn Then
       If Trim(txtCustomer(1)) <> "" And IsDate(txtCustomer(1)) = False Then
          Call doMsgDisplay("ASSL4004")
          Exit Sub
       End If
       Call doLoadData
    End If
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub doLoadData(Optional strCon As String)

Dim adrsCustomer As New ADODB.Recordset
Dim lstItem  As ListItem

Dim strsql As String
If strCon = "" Then
   If Trim(txtCustomer(0)) = "" And Trim(txtCustomer(1)) = "" And Trim(txtCustomer(2)) = "" And Trim(txtCustomer(3)) = "" And Trim(txtCustomer(4)) = "" Then
      txtCustomer(0).SetFocus
      Exit Sub
   End If
End If

    strsql = " Select a.T_BrNo,a.T_AMCContractNumber,a.D_AMCContractDate,a.T_CustCode,a.T_AreaCode, " & _
            " a.N_AMCContractValue,a.N_BillType,a.T_CustName,a.T_DeptName,a.T_AreaName  " & _
            " FROM Tbl_Amc_Header_ho as a where a.N_AMCContractValue > 0 and a.t_div in('12','22','21','17') and a.t_conflag not in ('CAN','DEL')"
  
    If Trim(txtCustomer(0)) <> "" And Trim(txtCustomer(0)) <> "0" Then
       strsql = strsql & " And a.T_CustName like '" & Trim(txtCustomer(0)) & "%' "
    End If
    
    If Trim(txtCustomer(1)) <> "" Then
       strsql = strsql & " And a.D_AMCContractDate = " & glblDateConnect & Format(txtCustomer(1), glblDateFormat) & glblDateConnect & ""
    End If
         
    If Trim(txtCustomer(2)) <> "" Then
       strsql = strsql & " And a.T_AMCContractNumber like '%" & Trim(txtCustomer(2)) & "%' "
    End If
    
    If Trim(txtCustomer(3)) <> "" Then
       strsql = strsql & " And a.T_AreaName like '" & Trim(txtCustomer(3)) & "%' "
    End If

If Trim(txtCustomer(4)) <> "" Then
       strsql = strsql & " And a.T_BrNo like '%" & Trim(txtCustomer(4)) & "%' "
    End If
    If strCon <> "" Then strsql = strsql & " And a.D_AMCContractDate = " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & ""

strsql = strsql & " Order By a.T_CustName"

Call doSqlSelect(strsql, adrsCustomer)

lvwAmc.ListItems.Clear
If adrsCustomer.RecordCount > 0 Then
   adrsCustomer.MoveFirst
   Do Until adrsCustomer.EOF
      With lvwAmc
           Set lstItem = .ListItems.Add(, , adrsCustomer.AbsolutePosition)
           If Not IsNull(adrsCustomer("T_CustName")) Then lstItem.SubItems(1) = adrsCustomer("T_CustName")
           If Not IsNull(adrsCustomer("T_AreaName")) Then lstItem.SubItems(2) = adrsCustomer("T_AreaName")
           If Not IsNull(adrsCustomer("D_AMCContractDate")) Then lstItem.SubItems(3) = Format(adrsCustomer("D_AMCContractDate"), "dd/MMM/yyyy")
           If Not IsNull(adrsCustomer("T_AMCContractNumber")) Then lstItem.SubItems(4) = adrsCustomer("T_AMCContractNumber")
           If Not IsNull(adrsCustomer("N_BillType")) Then lstItem.SubItems(5) = adrsCustomer("N_BillType")
           If Not IsNull(adrsCustomer("N_AMCContractValue")) Then lstItem.SubItems(6) = adrsCustomer("N_AMCContractValue")
           adrsCustomer.MoveNext
           
      End With
   Loop
'Else
'   Call doMsgDisplay("ASSL2006")
End If
Set adrsCustomer = Nothing
Set lstItem = Nothing
End Sub

Private Function doAddLocCtrls()
Dim intIndx As Integer
intIndx = txtLoc.count

VScrollLoc.Container = pctLocOuter
If VScrollLoc.Height + txtLoc(0).Height >= pctLocOuter.Height Then
   VScrollLoc.Height = pctLocOuter.Height
   VScrollLoc.Visible = True
Else
   VScrollLoc.Height = VScrollLoc.Height + txtLoc(0).Height
   VScrollLoc.Visible = True
End If

Load txtLocNo(intIndx)
     txtLocNo(intIndx).Top = txtLocNo(intIndx - 1).Top + txtLocNo(intIndx - 1).Height
     txtLocNo(intIndx).Left = txtLocNo(intIndx - 1).Left
     txtLocNo(intIndx).Container = PctLocInner
     txtLocNo(intIndx).TabIndex = txtLocNo(intIndx - 1).TabIndex + 1
     txtLocNo(intIndx).Tag = ""
     txtLocNo(intIndx) = ""
     txtLocNo(intIndx).Visible = True

Load txtLoc(intIndx)
     txtLoc(intIndx).Top = txtLoc(intIndx - 1).Top + txtLoc(intIndx - 1).Height
     txtLoc(intIndx).Left = txtLoc(intIndx - 1).Left
     txtLoc(intIndx).Container = PctLocInner
     txtLoc(intIndx).TabIndex = txtLoc(intIndx - 1).TabIndex + 1
     txtLoc(intIndx).Tag = ""
     txtLoc(intIndx) = ""
     txtLoc(intIndx).Visible = True

Load imgHelpLoc(intIndx)
     imgHelpLoc(intIndx).Top = imgHelpLoc(intIndx - 1).Top + imgHelpLoc(intIndx - 1).Height
     imgHelpLoc(intIndx).Left = imgHelpLoc(intIndx - 1).Left
     imgHelpLoc(intIndx).Container = PctLocInner
     imgHelpLoc(intIndx).Visible = True

Load txtAmt(intIndx)
     txtAmt(intIndx).Top = txtAmt(intIndx - 1).Top + txtAmt(intIndx - 1).Height
     txtAmt(intIndx).Left = txtAmt(intIndx - 1).Left
     txtAmt(intIndx).Container = PctLocInner
     txtAmt(intIndx) = ""
     txtAmt(intIndx).TabIndex = txtLoc(intIndx).TabIndex + 1
     txtAmt(intIndx).Visible = True

Load txtBillLoc(intIndx)
     txtBillLoc(intIndx).Top = txtBillLoc(intIndx - 1).Top + txtBillLoc(intIndx - 1).Height
     txtBillLoc(intIndx).Left = txtBillLoc(intIndx - 1).Left
     txtBillLoc(intIndx).Container = PctLocInner
     txtBillLoc(intIndx) = ""
     txtBillLoc(intIndx).TabIndex = txtAmt(intIndx).TabIndex + 1
     txtBillLoc(intIndx).Visible = True

Load imgHelpBillLoc(intIndx)
     imgHelpBillLoc(intIndx).Top = imgHelpBillLoc(intIndx - 1).Top + imgHelpBillLoc(intIndx - 1).Height
     imgHelpBillLoc(intIndx).Left = imgHelpBillLoc(intIndx - 1).Left
     imgHelpBillLoc(intIndx).Container = PctLocInner
     imgHelpBillLoc(intIndx).Visible = True

Load lblLocAdd(intIndx)
     lblLocAdd(intIndx).FontSize = 10
     lblLocAdd(intIndx).FontBold = True
     lblLocAdd(intIndx).Top = lblLocAdd(intIndx - 1).Top + txtLoc(intIndx - 1).Height
     lblLocAdd(intIndx).Left = lblLocAdd(intIndx - 1).Left
     lblLocAdd(intIndx).Container = PctLocInner
     lblLocAdd(intIndx).Visible = True

Load lblLocDelete(intIndx)
     lblLocDelete(intIndx).FontSize = 10
     lblLocDelete(intIndx).FontBold = True
     lblLocDelete(intIndx).Top = lblLocDelete(intIndx - 1).Top + txtLoc(intIndx - 1).Height
     lblLocDelete(intIndx).Left = lblLocDelete(intIndx - 1).Left
     lblLocDelete(intIndx).Container = PctLocInner
     lblLocDelete(intIndx).Visible = True

     txtLocNo(0) = 1
     txtLocNo(intIndx) = intIndx + 1
     txtLocNo(intIndx).Tag = Val(txtLocNo(intIndx - 1)) + 1

     PctLocInner.Height = txtLoc(intIndx).Top + txtLoc(intIndx).Height

If PctLocInner.Height > pctLocOuter.Height Then
   VScrollLoc.Max = PctLocInner.Height - pctLocOuter.Height
End If
End Function


Private Function doDeleteLocCntrl(Index As Integer)
Dim iLoop As Integer

    txtLocNo(Index) = ""
    txtLocNo(Index).Tag = ""
    txtLoc(Index) = ""
    txtLoc(Index).Tag = ""
    txtAmt(Index) = ""
    txtBillLoc(Index) = ""
    txtBillLoc(Index).Tag = ""

    txtLocNo(0) = 1
    txtLocNo(0).Tag = 1
    If txtLoc.count > 1 Then
       For iLoop = Index To txtLoc.count - 2
           txtLocNo(iLoop) = iLoop
           txtLocNo(iLoop).Tag = txtLocNo(iLoop + 1).Tag
           txtLoc(iLoop) = txtLoc(iLoop + 1)
           txtLoc(iLoop).Tag = txtLoc(iLoop + 1).Tag
           txtAmt(iLoop) = txtAmt(iLoop + 1)
           txtBillLoc(iLoop) = txtBillLoc(iLoop + 1)
           txtBillLoc(iLoop).Tag = txtBillLoc(iLoop + 1).Tag

       Next iLoop
       PctLocInner.Height = PctLocInner.Height - txtLoc(0).Height
       If PctLocInner.Height < pctLocOuter.Height Then
          VScrollLoc.Height = 285 * (txtLoc.count - 1)
       End If

       On Error Resume Next
       iLoop = txtLoc.count - 1
       Unload txtLocNo(iLoop)
       Unload txtLoc(iLoop)
       Unload txtAmt(iLoop)
       Unload txtBillLoc(iLoop)
       Unload imgHelpLoc(iLoop)
       Unload imgHelpBillLoc(iLoop)
       Unload lblLocAdd(iLoop)
       Unload lblLocDelete(iLoop)
    Else
       VScrollLoc.Height = txtLoc(0).Height
    End If
    PctLocInner.Top = 0
End Function
Private Sub LocScroll()
If VScrollLoc.Visible Then
   VScrollLoc.SmallChange = txtLoc(0).Height
   If PctLocInner.Height > pctLocOuter.Height Then
      PctLocInner.Top = -VScrollLoc.Value
   End If
End If
End Sub

Private Sub VScrollLoc_Change()
    Call LocScroll
End Sub

Private Sub VScrollLoc_Scroll()
    Call LocScroll
End Sub

Private Function doDelLocCntrl()
Dim iLoop As Integer

    txtLocNo(0) = 1
    txtLoc(0) = ""
    txtAmt(0) = ""
    txtBillLoc(0) = ""

    If txtLoc.count > 1 Then
       For iLoop = 1 To txtLoc.count - 1
           Unload txtLocNo(iLoop)
           Unload txtLoc(iLoop)
           Unload imgHelpLoc(iLoop)
           Unload txtAmt(iLoop)
           Unload txtBillLoc(iLoop)
           Unload imgHelpBillLoc(iLoop)
           Unload lblLocAdd(iLoop)
           Unload lblLocDelete(iLoop)
       Next iLoop
    End If
    VScrollLoc.Height = txtLoc(0).Height
    PctLocInner.Top = 0

End Function

Private Sub do4fms()
Label14(11).Visible = False
txtConfig.Visible = False
txtmcno.Visible = False
txtAMCVal.Visible = False
txtprdtyp = "FMS"
txtprdtyp.Tag = "F"
txtConfig = "FMS"
imgHelpDetProdMake.Enabled = False
imgHelpDetProType.Enabled = False
txtprdtyp.Enabled = False
txtPrdMak.Enabled = False
txtPrdMak = "FMS"
txtPrdMak.Tag = "F"
If cboAmcType.ListCount = 0 Then
    Call doUserListadd(cboAmcType, "AMC", "ASC", "FMS", "ONE TIME", "ON CALL", "PS")
End If
cboAmcType = "FMS"
cboAmcType.Enabled = False

End Sub
Private Function doSellocation_copy(blnFlag As Boolean, txtName As Control)
Dim strsql As String
    strsql = " Select T_AName,T_sourceid FROM tbl_Area Order By T_AName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Location List", Replace(Trim(txtName), "'", "''"), blnFlag)
    txtName.Text = strSelName
    lblSupLoc.Tag = strSelCode
'    txtName.Tag = strSelCode
    If txtName.Name = "txtOrgLoc" Then lblOrgLoc.Tag = strSelCode
    If txtName.Name = "txtSupLoc" Then lblSupLoc.Tag = strSelCode
    
End Function
