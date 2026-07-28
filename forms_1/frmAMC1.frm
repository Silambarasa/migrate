VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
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
      Height          =   5775
      Left            =   315
      TabIndex        =   181
      Top             =   720
      Visible         =   0   'False
      Width           =   11415
      Begin VB.TextBox txtSunBillArea 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7680
         MaxLength       =   50
         TabIndex        =   72
         Tag             =   "Billing Location"
         Top             =   240
         Width           =   3120
      End
      Begin VB.TextBox txtAMC 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7680
         MaxLength       =   50
         TabIndex        =   84
         Tag             =   "AMC Value"
         Top             =   2235
         Width           =   1680
      End
      Begin VB.ComboBox cboAMCTyp 
         ForeColor       =   &H00000000&
         Height          =   315
         ItemData        =   "frmAMC1.frx":0000
         Left            =   2160
         List            =   "frmAMC1.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   83
         Top             =   2220
         Width           =   1575
      End
      Begin VB.CommandButton cmdSunCancel 
         Appearance      =   0  'Flat
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   255
         Left            =   10080
         Style           =   1  'Graphical
         TabIndex        =   91
         Top             =   5310
         Width           =   1095
      End
      Begin VB.CommandButton cmdSunOk 
         Caption         =   "Ok"
         Height          =   255
         Left            =   8880
         Style           =   1  'Graphical
         TabIndex        =   90
         Top             =   5310
         Width           =   1095
      End
      Begin VB.TextBox txtPrdtConfig 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7680
         MaxLength       =   70
         TabIndex        =   80
         Top             =   1560
         Width           =   3375
      End
      Begin VB.TextBox txtMachineNo 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   81
         ToolTipText     =   "Maximum Length 50"
         Top             =   1890
         Width           =   3480
      End
      Begin VB.TextBox txtCustrArea 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   73
         Top             =   575
         Width           =   3240
      End
      Begin VB.TextBox txtCustrAdd 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   200
         TabIndex        =   75
         Tag             =   "Customer Address"
         Top             =   900
         Width           =   3495
      End
      Begin VB.TextBox txtSuppArea 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   71
         Tag             =   "Supporting Location"
         Top             =   240
         Width           =   3240
      End
      Begin VB.TextBox txtCustrDept 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7680
         MaxLength       =   50
         TabIndex        =   74
         Top             =   575
         Width           =   3120
      End
      Begin VB.TextBox txtPrdtMake 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   7680
         MaxLength       =   50
         TabIndex        =   78
         ToolTipText     =   "Maximum Length 50"
         Top             =   1230
         Width           =   3360
      End
      Begin VB.TextBox txtPrdtType 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   77
         ToolTipText     =   "Maximum Length 50"
         Top             =   1230
         Width           =   3255
      End
      Begin VB.TextBox txtPrdtModel 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   79
         ToolTipText     =   "Maximum Length 50"
         Top             =   1560
         Width           =   3255
      End
      Begin VB.TextBox txtHostId 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7680
         MaxLength       =   200
         TabIndex        =   82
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
         TabIndex        =   182
         Top             =   3120
         Width           =   10905
         Begin VB.PictureBox pctSunInner 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   285
            Left            =   -120
            ScaleHeight     =   285
            ScaleWidth      =   10455
            TabIndex        =   184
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
               TabIndex        =   88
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
               TabIndex        =   86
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
               TabIndex        =   89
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
               TabIndex        =   85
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
               TabIndex        =   87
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
               TabIndex        =   186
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
               TabIndex        =   185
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
            TabIndex        =   183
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
         TabIndex        =   76
         Top             =   900
         Width           =   3375
      End
      Begin VB.Image imgHelpSunType 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   5400
         Stretch         =   -1  'True
         Top             =   1200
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
      Begin VB.Label lblSunBillArea 
         BackStyle       =   0  'Transparent
         Caption         =   "Billing Area"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5880
         TabIndex        =   220
         Top             =   255
         Width           =   1575
      End
      Begin VB.Label Label59 
         BackStyle       =   0  'Transparent
         Caption         =   "AMC Value"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5880
         TabIndex        =   219
         Top             =   2250
         Width           =   975
      End
      Begin VB.Label Label47 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Config."
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5880
         TabIndex        =   203
         Top             =   1605
         Width           =   615
      End
      Begin VB.Label Label46 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "AMC Type"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   202
         Top             =   2280
         Width           =   870
      End
      Begin VB.Label Label45 
         BackStyle       =   0  'Transparent
         Caption         =   "M/C No"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   201
         Top             =   1905
         Width           =   1215
      End
      Begin VB.Label Label44 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Product Category"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5880
         TabIndex        =   200
         Top             =   945
         Width           =   1500
      End
      Begin VB.Label lblprdmodel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Product Model"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   199
         Top             =   1605
         Width           =   1200
      End
      Begin VB.Label lblprdtype 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Product Type"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   198
         Top             =   1275
         Width           =   1125
      End
      Begin VB.Label Label31 
         BackStyle       =   0  'Transparent
         Caption         =   "Product Make"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5880
         TabIndex        =   197
         Top             =   1245
         Width           =   1215
      End
      Begin VB.Label lblCustrArea 
         BackStyle       =   0  'Transparent
         Caption         =   "Customer Area"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   196
         Top             =   585
         Width           =   1575
      End
      Begin VB.Label Label24 
         BackStyle       =   0  'Transparent
         Caption         =   "Supporting Area"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   195
         Top             =   255
         Width           =   1575
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cust. Address"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   194
         Top             =   945
         Width           =   1200
      End
      Begin VB.Shape Shape12 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   2505
         Left            =   120
         Top             =   120
         Width           =   11175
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
         Left            =   5385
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
         Width           =   255
      End
      Begin VB.Label lblCustrDept 
         BackStyle       =   0  'Transparent
         Caption         =   "Customer Dept"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5880
         TabIndex        =   193
         Top             =   590
         Width           =   1335
      End
      Begin VB.Label Label48 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Host Id"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5880
         TabIndex        =   192
         Top             =   1935
         Width           =   615
      End
      Begin VB.Shape Shape14 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   2955
         Left            =   120
         Top             =   2760
         Width           =   11175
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
         TabIndex        =   191
         Top             =   2880
         Width           =   1305
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblReq 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         Caption         =   " Sr#"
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
         Index           =   3
         Left            =   240
         TabIndex        =   190
         Top             =   2880
         Width           =   465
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
         TabIndex        =   189
         Top             =   2880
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
         TabIndex        =   188
         Top             =   2880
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
         TabIndex        =   187
         Top             =   2880
         Width           =   2355
      End
   End
   Begin VB.Frame fraModify 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   2775
      Left            =   435
      TabIndex        =   167
      Top             =   3600
      Width           =   11175
      Begin VB.TextBox txtSkillSet 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   68
         Top             =   1995
         Width           =   5880
      End
      Begin VB.TextBox txtNoEngineers 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5280
         MaxLength       =   50
         TabIndex        =   66
         Top             =   1635
         Width           =   2160
      End
      Begin VB.TextBox txtSiteName 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   8900
         MaxLength       =   50
         TabIndex        =   67
         Top             =   1635
         Width           =   2055
      End
      Begin VB.TextBox txtAMCVal 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   8900
         MaxLength       =   50
         TabIndex        =   64
         Tag             =   "AMC Value"
         Top             =   1290
         Width           =   2055
      End
      Begin VB.TextBox txtBillingArea 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5280
         MaxLength       =   50
         TabIndex        =   54
         Tag             =   "Billing Location"
         Top             =   270
         Width           =   1920
      End
      Begin VB.ComboBox cboProdDtlCat 
         Height          =   315
         Left            =   8900
         Style           =   2  'Dropdown List
         TabIndex        =   58
         Tag             =   "Product Category"
         Top             =   595
         Width           =   2055
      End
      Begin VB.TextBox txtPrdMdl 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   8900
         MaxLength       =   50
         TabIndex        =   61
         Tag             =   "Product Model"
         Top             =   950
         Width           =   1800
      End
      Begin VB.TextBox txtPrdTyp 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   59
         Tag             =   "Product Type"
         Top             =   950
         Width           =   2040
      End
      Begin VB.TextBox txtPrdMak 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5280
         MaxLength       =   50
         TabIndex        =   60
         Tag             =   "Make"
         Top             =   950
         Width           =   1920
      End
      Begin VB.TextBox txtCstDept 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   56
         Top             =   610
         Width           =   2040
      End
      Begin VB.TextBox txtSupArea 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   53
         Tag             =   "Supporting Location"
         Top             =   270
         Width           =   2040
      End
      Begin VB.TextBox txtCustAdd 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5280
         MaxLength       =   200
         TabIndex        =   57
         Tag             =   "Customer Address"
         Top             =   610
         Width           =   2175
      End
      Begin VB.TextBox txtCstArea 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   8900
         MaxLength       =   50
         TabIndex        =   55
         Tag             =   "Customer Area"
         Top             =   270
         Width           =   1800
      End
      Begin VB.TextBox txtmcno 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5280
         MaxLength       =   50
         TabIndex        =   63
         Top             =   1290
         Width           =   2160
      End
      Begin VB.TextBox txtConfig 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1560
         MaxLength       =   70
         MultiLine       =   -1  'True
         TabIndex        =   62
         Top             =   1290
         Width           =   2295
      End
      Begin VB.CommandButton cmdOkModify 
         Caption         =   "Ok"
         Height          =   255
         Left            =   8880
         Style           =   1  'Graphical
         TabIndex        =   69
         Top             =   2370
         Width           =   975
      End
      Begin VB.CommandButton cmdCancelModify 
         Appearance      =   0  'Flat
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   255
         Left            =   9960
         Style           =   1  'Graphical
         TabIndex        =   70
         Top             =   2370
         Width           =   975
      End
      Begin VB.ComboBox cboAmcType 
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1560
         Style           =   2  'Dropdown List
         TabIndex        =   65
         Tag             =   "AMC Type"
         Top             =   1620
         Width           =   2295
      End
      Begin VB.Label Label52 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Skill Set"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   150
         TabIndex        =   212
         Top             =   2040
         Width           =   705
      End
      Begin VB.Label Label51 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "No. of Enginers"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3960
         TabIndex        =   211
         Top             =   1680
         Width           =   1305
      End
      Begin VB.Label Label50 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Site Name"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7560
         TabIndex        =   210
         Top             =   1680
         Width           =   885
      End
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "AMC Value"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7560
         TabIndex        =   209
         Top             =   1335
         Width           =   930
      End
      Begin VB.Label lblBillingArea 
         BackStyle       =   0  'Transparent
         Caption         =   "Billing Loc"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3960
         TabIndex        =   208
         Top             =   285
         Width           =   975
      End
      Begin VB.Image imgHelpBillingArea 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   7200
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
         Top             =   950
         Width           =   255
      End
      Begin VB.Image imgHelpProdModel 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   10685
         Stretch         =   -1  'True
         Top             =   950
         Width           =   255
      End
      Begin VB.Image imgHelpDetProType 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   3600
         Stretch         =   -1  'True
         Top             =   950
         Width           =   255
      End
      Begin VB.Label lblCstDept 
         BackStyle       =   0  'Transparent
         Caption         =   "Customer Dept"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   150
         TabIndex        =   178
         Top             =   625
         Width           =   1335
      End
      Begin VB.Image imgHelpCstDept 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   3600
         Stretch         =   -1  'True
         Top             =   610
         Width           =   255
      End
      Begin VB.Image imgHelpCstArea 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   10685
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
      Begin VB.Shape Shape11 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   2625
         Left            =   45
         Top             =   120
         Width           =   11070
      End
      Begin VB.Label Label27 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cust. Address"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3960
         TabIndex        =   177
         Top             =   655
         Width           =   1200
      End
      Begin VB.Label Label29 
         BackStyle       =   0  'Transparent
         Caption         =   "Supp Location"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   150
         TabIndex        =   176
         Top             =   285
         Width           =   1335
      End
      Begin VB.Label lblCstArea 
         BackStyle       =   0  'Transparent
         Caption         =   "Cust Area"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   7560
         TabIndex        =   175
         Top             =   285
         Width           =   1095
      End
      Begin VB.Label Label32 
         BackStyle       =   0  'Transparent
         Caption         =   "Product Make"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3960
         TabIndex        =   174
         Top             =   965
         Width           =   1215
      End
      Begin VB.Label Label33 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Product Type"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   150
         TabIndex        =   173
         Top             =   995
         Width           =   1125
      End
      Begin VB.Label lblModel2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Product Model"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7560
         TabIndex        =   172
         Top             =   995
         Width           =   1200
      End
      Begin VB.Label Label35 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Prod Category"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7560
         TabIndex        =   171
         Top             =   655
         Width           =   1245
      End
      Begin VB.Label Label30 
         BackStyle       =   0  'Transparent
         Caption         =   "M/C No"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3960
         TabIndex        =   170
         Top             =   1305
         Width           =   735
      End
      Begin VB.Label Label36 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "AMC Type"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   150
         TabIndex        =   169
         Top             =   1680
         Width           =   870
      End
      Begin VB.Label Label37 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Config."
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   150
         TabIndex        =   168
         Top             =   1335
         Width           =   615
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
      Height          =   7260
      Left            =   0
      TabIndex        =   114
      Top             =   0
      Visible         =   0   'False
      Width           =   12255
      Begin VB.CommandButton cmdOk 
         Caption         =   "Ok"
         Height          =   300
         Left            =   9240
         Style           =   1  'Graphical
         TabIndex        =   99
         Top             =   6780
         Width           =   1125
      End
      Begin VB.CommandButton cmdCancel 
         Appearance      =   0  'Flat
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   300
         Left            =   10440
         Style           =   1  'Graphical
         TabIndex        =   100
         Top             =   6780
         Width           =   1000
      End
      Begin TabDlg.SSTab SSTAmc 
         Height          =   6255
         Left            =   240
         TabIndex        =   119
         Top             =   360
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   11033
         _Version        =   393216
         Tabs            =   4
         TabsPerRow      =   4
         TabHeight       =   520
         TabCaption(0)   =   "Contract Details"
         TabPicture(0)   =   "frmAMC1.frx":0004
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "imgHelpManage"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "Label7"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "Label9"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "Label21"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "Label3"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "Label4"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "Label43"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "Label5"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "Label42"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "Label15"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "Label17"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "lblCustName"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "Shape2"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).Control(13)=   "lblDept"
         Tab(0).Control(13).Enabled=   0   'False
         Tab(0).Control(14)=   "lblArea"
         Tab(0).Control(14).Enabled=   0   'False
         Tab(0).Control(15)=   "Label1"
         Tab(0).Control(15).Enabled=   0   'False
         Tab(0).Control(16)=   "Label2"
         Tab(0).Control(16).Enabled=   0   'False
         Tab(0).Control(17)=   "Label25"
         Tab(0).Control(17).Enabled=   0   'False
         Tab(0).Control(18)=   "Label38"
         Tab(0).Control(18).Enabled=   0   'False
         Tab(0).Control(19)=   "imgHelpPayMode"
         Tab(0).Control(19).Enabled=   0   'False
         Tab(0).Control(20)=   "Label8"
         Tab(0).Control(20).Enabled=   0   'False
         Tab(0).Control(21)=   "Label10"
         Tab(0).Control(21).Enabled=   0   'False
         Tab(0).Control(22)=   "Label26"
         Tab(0).Control(22).Enabled=   0   'False
         Tab(0).Control(23)=   "Label49"
         Tab(0).Control(23).Enabled=   0   'False
         Tab(0).Control(24)=   "lblReq(14)"
         Tab(0).Control(24).Enabled=   0   'False
         Tab(0).Control(25)=   "lblReq(13)"
         Tab(0).Control(25).Enabled=   0   'False
         Tab(0).Control(26)=   "lblReq(12)"
         Tab(0).Control(26).Enabled=   0   'False
         Tab(0).Control(27)=   "lblReq(11)"
         Tab(0).Control(27).Enabled=   0   'False
         Tab(0).Control(28)=   "Shape16"
         Tab(0).Control(28).Enabled=   0   'False
         Tab(0).Control(29)=   "imgHelpOrgLoc"
         Tab(0).Control(29).Enabled=   0   'False
         Tab(0).Control(30)=   "lblOrgLoc"
         Tab(0).Control(30).Enabled=   0   'False
         Tab(0).Control(31)=   "Shape4"
         Tab(0).Control(31).Enabled=   0   'False
         Tab(0).Control(32)=   "dtpPODate"
         Tab(0).Control(32).Enabled=   0   'False
         Tab(0).Control(33)=   "dtpAmcEndDate"
         Tab(0).Control(33).Enabled=   0   'False
         Tab(0).Control(34)=   "dtpAmcStartDate"
         Tab(0).Control(34).Enabled=   0   'False
         Tab(0).Control(35)=   "dtpAmcDate"
         Tab(0).Control(35).Enabled=   0   'False
         Tab(0).Control(36)=   "txtSpecialCommitment"
         Tab(0).Control(36).Enabled=   0   'False
         Tab(0).Control(37)=   "txtContractValue"
         Tab(0).Control(37).Enabled=   0   'False
         Tab(0).Control(38)=   "txtAmcContractNumber"
         Tab(0).Control(38).Enabled=   0   'False
         Tab(0).Control(39)=   "txtNoOfMonths"
         Tab(0).Control(39).Enabled=   0   'False
         Tab(0).Control(40)=   "txtPOReference"
         Tab(0).Control(40).Enabled=   0   'False
         Tab(0).Control(41)=   "txtCustomerName"
         Tab(0).Control(41).Enabled=   0   'False
         Tab(0).Control(42)=   "lstCommon"
         Tab(0).Control(42).Enabled=   0   'False
         Tab(0).Control(43)=   "cmdInsert"
         Tab(0).Control(43).Enabled=   0   'False
         Tab(0).Control(44)=   "txtDept"
         Tab(0).Control(44).Enabled=   0   'False
         Tab(0).Control(45)=   "txtArea"
         Tab(0).Control(45).Enabled=   0   'False
         Tab(0).Control(46)=   "cboSlaType"
         Tab(0).Control(46).Enabled=   0   'False
         Tab(0).Control(47)=   "txtSlaRemarks"
         Tab(0).Control(47).Enabled=   0   'False
         Tab(0).Control(48)=   "cboPmFrequency"
         Tab(0).Control(48).Enabled=   0   'False
         Tab(0).Control(49)=   "txtSearch"
         Tab(0).Control(49).Enabled=   0   'False
         Tab(0).Control(50)=   "txtPayMode"
         Tab(0).Control(50).Enabled=   0   'False
         Tab(0).Control(51)=   "cboResponse"
         Tab(0).Control(51).Enabled=   0   'False
         Tab(0).Control(52)=   "cboResolution"
         Tab(0).Control(52).Enabled=   0   'False
         Tab(0).Control(53)=   "cboOLSR"
         Tab(0).Control(53).Enabled=   0   'False
         Tab(0).Control(54)=   "txtBillValue"
         Tab(0).Control(54).Enabled=   0   'False
         Tab(0).Control(55)=   "pctLocOuter"
         Tab(0).Control(55).Enabled=   0   'False
         Tab(0).Control(56)=   "txtOrgLoc"
         Tab(0).Control(56).Enabled=   0   'False
         Tab(0).Control(57)=   "optNew"
         Tab(0).Control(57).Enabled=   0   'False
         Tab(0).Control(58)=   "optW2A"
         Tab(0).Control(58).Enabled=   0   'False
         Tab(0).Control(59)=   "optA2A"
         Tab(0).Control(59).Enabled=   0   'False
         Tab(0).ControlCount=   60
         TabCaption(1)   =   "Machine Details"
         TabPicture(1)   =   "frmAMC1.frx":0020
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Shape3"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).Control(1)=   "Shape5"
         Tab(1).Control(1).Enabled=   0   'False
         Tab(1).Control(2)=   "lblConNo"
         Tab(1).Control(2).Enabled=   0   'False
         Tab(1).Control(3)=   "lblConDate"
         Tab(1).Control(3).Enabled=   0   'False
         Tab(1).Control(4)=   "Shape6"
         Tab(1).Control(4).Enabled=   0   'False
         Tab(1).Control(5)=   "imgHelpConNo"
         Tab(1).Control(5).Enabled=   0   'False
         Tab(1).Control(6)=   "Label12"
         Tab(1).Control(6).Enabled=   0   'False
         Tab(1).Control(7)=   "fraGrdDtl"
         Tab(1).Control(7).Enabled=   0   'False
         Tab(1).Control(8)=   "fraCtlDtl"
         Tab(1).Control(8).Enabled=   0   'False
         Tab(1).Control(9)=   "cboType"
         Tab(1).Control(9).Enabled=   0   'False
         Tab(1).Control(10)=   "cboDate"
         Tab(1).Control(10).Enabled=   0   'False
         Tab(1).Control(11)=   "fraEntryDtl"
         Tab(1).Control(11).Enabled=   0   'False
         Tab(1).Control(12)=   "txtConNo"
         Tab(1).Control(12).Enabled=   0   'False
         Tab(1).Control(13)=   "cmdAll"
         Tab(1).Control(13).Enabled=   0   'False
         Tab(1).ControlCount=   14
         TabCaption(2)   =   "Bill Details"
         TabPicture(2)   =   "frmAMC1.frx":003C
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "lblReq(10)"
         Tab(2).Control(1)=   "lblReq(8)"
         Tab(2).Control(2)=   "lblReq(6)"
         Tab(2).Control(3)=   "lblReq(4)"
         Tab(2).Control(4)=   "Shape10"
         Tab(2).Control(5)=   "lblReq(1)"
         Tab(2).Control(6)=   "pctOuter"
         Tab(2).ControlCount=   7
         TabCaption(3)   =   "Spectrum Details"
         TabPicture(3)   =   "frmAMC1.frx":0058
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "Shape15"
         Tab(3).Control(0).Enabled=   0   'False
         Tab(3).Control(1)=   "msfSundtls"
         Tab(3).Control(1).Enabled=   0   'False
         Tab(3).ControlCount=   2
         Begin VB.CommandButton cmdAll 
            Caption         =   "Ok"
            Height          =   255
            Left            =   -64800
            Style           =   1  'Graphical
            TabIndex        =   235
            Top             =   705
            Width           =   975
         End
         Begin VB.OptionButton optA2A 
            BackColor       =   &H8000000A&
            Caption         =   "A 2 A"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   10320
            TabIndex        =   233
            Top             =   720
            Width           =   855
         End
         Begin VB.OptionButton optW2A 
            BackColor       =   &H8000000A&
            Caption         =   "W 2 A"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   8520
            TabIndex        =   232
            Top             =   720
            Width           =   855
         End
         Begin VB.OptionButton optNew 
            BackColor       =   &H8000000A&
            Caption         =   "New"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   6840
            TabIndex        =   231
            Top             =   720
            Value           =   -1  'True
            Width           =   735
         End
         Begin VB.TextBox txtOrgLoc 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1560
            MaxLength       =   50
            TabIndex        =   12
            Tag             =   "Originating Location"
            Top             =   1500
            Width           =   2040
         End
         Begin VB.PictureBox pctLocOuter 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   990
            Left            =   360
            ScaleHeight     =   943.448
            ScaleMode       =   0  'User
            ScaleWidth      =   6075
            TabIndex        =   221
            Top             =   4920
            Width           =   6105
            Begin VB.PictureBox PctLocInner 
               Appearance      =   0  'Flat
               BorderStyle     =   0  'None
               ForeColor       =   &H80000008&
               Height          =   285
               Left            =   -120
               ScaleHeight     =   285
               ScaleWidth      =   5895
               TabIndex        =   223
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
                  TabIndex        =   225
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
                  TabIndex        =   224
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
               TabIndex        =   222
               Top             =   0
               Width           =   255
            End
         End
         Begin VB.TextBox txtBillValue 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   5160
            MaxLength       =   10
            TabIndex        =   19
            Tag             =   "Billing Amount"
            ToolTipText     =   "Enter Total Contract Value"
            Top             =   2400
            Width           =   1455
         End
         Begin VB.ComboBox cboOLSR 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   1560
            Style           =   2  'Dropdown List
            TabIndex        =   18
            Tag             =   "Olsr Flag"
            Top             =   2400
            Width           =   2295
         End
         Begin VB.ComboBox cboResolution 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   5160
            Style           =   2  'Dropdown List
            TabIndex        =   26
            ToolTipText     =   "Select Mode Of Payment"
            Top             =   3420
            Width           =   1455
         End
         Begin VB.ComboBox cboResponse 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   1560
            Style           =   2  'Dropdown List
            TabIndex        =   25
            ToolTipText     =   "Select Mode Of Payment"
            Top             =   3420
            Width           =   2295
         End
         Begin VB.TextBox txtConNo 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   -67560
            MaxLength       =   50
            TabIndex        =   92
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   690
            Width           =   1320
         End
         Begin VB.TextBox txtPayMode 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1560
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
            Left            =   8640
            MaxLength       =   50
            TabIndex        =   7
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   1155
            Width           =   2640
         End
         Begin VB.ComboBox cboPmFrequency 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   5160
            Style           =   2  'Dropdown List
            TabIndex        =   24
            ToolTipText     =   "Select Mode Of Payment"
            Top             =   3060
            Width           =   1455
         End
         Begin VB.PictureBox pctOuter 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   2700
            Left            =   -74160
            ScaleHeight     =   2670
            ScaleWidth      =   9675
            TabIndex        =   153
            Top             =   1680
            Width           =   9705
            Begin VB.PictureBox pctInner 
               Appearance      =   0  'Flat
               BorderStyle     =   0  'None
               ForeColor       =   &H80000008&
               Height          =   270
               Left            =   -120
               ScaleHeight     =   270
               ScaleWidth      =   9495
               TabIndex        =   155
               Top             =   0
               Width           =   9495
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
                  Left            =   6720
                  Locked          =   -1  'True
                  MaxLength       =   40
                  TabIndex        =   98
                  Tag             =   "Quantity"
                  Top             =   0
                  Width           =   2175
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
                  Left            =   4560
                  Locked          =   -1  'True
                  MaxLength       =   40
                  TabIndex        =   97
                  Tag             =   "Quantity"
                  Top             =   0
                  Width           =   2175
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
                  Left            =   2400
                  Locked          =   -1  'True
                  MaxLength       =   40
                  TabIndex        =   96
                  Tag             =   "Description"
                  ToolTipText     =   "Maximum Length 40"
                  Top             =   0
                  Width           =   2175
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
                  Left            =   600
                  Locked          =   -1  'True
                  MaxLength       =   40
                  TabIndex        =   95
                  Tag             =   "Item Code"
                  Top             =   0
                  Width           =   1815
               End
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
                  TabIndex        =   94
                  TabStop         =   0   'False
                  Top             =   0
                  Width           =   495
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
                  Left            =   9195
                  TabIndex        =   163
                  ToolTipText     =   "Click Here To Remove The Item"
                  Top             =   30
                  Width           =   135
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
                  Left            =   9000
                  TabIndex        =   162
                  ToolTipText     =   "Click Here To Add An Item"
                  Top             =   0
                  Width           =   165
                  WordWrap        =   -1  'True
               End
            End
            Begin VB.VScrollBar VScrollBilling 
               Height          =   270
               Left            =   9360
               TabIndex        =   154
               Top             =   0
               Width           =   255
            End
         End
         Begin VB.Frame fraEntryDtl 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   2775
            Left            =   -74760
            TabIndex        =   151
            Top             =   3240
            Width           =   11055
            Begin MSFlexGridLib.MSFlexGrid msfDelDtls 
               Height          =   975
               Left            =   120
               TabIndex        =   179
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
               Height          =   2415
               Left            =   120
               TabIndex        =   152
               Top             =   240
               Width           =   10815
               _ExtentX        =   19076
               _ExtentY        =   4260
               _Version        =   393216
               Cols            =   11
               FixedCols       =   0
               ForeColor       =   0
               BackColorBkg    =   16777215
               GridColor       =   8421504
               AllowUserResizing=   1
               Appearance      =   0
            End
            Begin VB.Shape Shape9 
               BorderColor     =   &H00008000&
               BorderWidth     =   2
               Height          =   2625
               Left            =   15
               Top             =   120
               Width           =   11000
            End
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
            Left            =   -70440
            Style           =   2  'Dropdown List
            TabIndex        =   34
            Top             =   675
            Width           =   1575
         End
         Begin VB.ComboBox cboType 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   -74640
            Style           =   2  'Dropdown List
            TabIndex        =   33
            Top             =   675
            Width           =   2175
         End
         Begin VB.TextBox txtSlaRemarks 
            Appearance      =   0  'Flat
            Height          =   405
            Left            =   1560
            MaxLength       =   250
            MultiLine       =   -1  'True
            TabIndex        =   28
            Top             =   4080
            Width           =   5055
         End
         Begin VB.ComboBox cboSlaType 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   1560
            Style           =   2  'Dropdown List
            TabIndex        =   23
            ToolTipText     =   "Select Mode Of Payment"
            Top             =   3060
            Width           =   2295
         End
         Begin VB.TextBox txtArea 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1560
            Locked          =   -1  'True
            TabIndex        =   10
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   1200
            Width           =   2280
         End
         Begin VB.TextBox txtDept 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1560
            Locked          =   -1  'True
            TabIndex        =   9
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   900
            Width           =   5040
         End
         Begin VB.CommandButton cmdInsert 
            Caption         =   "Insert"
            Height          =   285
            Left            =   5640
            Style           =   1  'Graphical
            TabIndex        =   132
            Top             =   585
            Width           =   960
         End
         Begin MSComctlLib.ListView lstCommon 
            Height          =   4455
            Left            =   6720
            TabIndex        =   131
            Top             =   1560
            Width           =   4575
            _ExtentX        =   8070
            _ExtentY        =   7858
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
            Height          =   285
            Left            =   1560
            Locked          =   -1  'True
            TabIndex        =   8
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   600
            Width           =   3720
         End
         Begin VB.TextBox txtPOReference 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1560
            MaxLength       =   25
            TabIndex        =   14
            ToolTipText     =   "Enter Purchase Order Reference Number"
            Top             =   1800
            Width           =   2295
         End
         Begin VB.TextBox txtNoOfMonths 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   3465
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
            Left            =   5160
            Locked          =   -1  'True
            MaxLength       =   25
            TabIndex        =   11
            Top             =   1200
            Width           =   1455
         End
         Begin VB.TextBox txtContractValue 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   5160
            MaxLength       =   10
            TabIndex        =   17
            Tag             =   "Contract Value"
            Top             =   2100
            Width           =   1455
         End
         Begin VB.TextBox txtSpecialCommitment 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1560
            MaxLength       =   50
            TabIndex        =   27
            ToolTipText     =   "Enter Special Commitments"
            Top             =   3765
            Width           =   5055
         End
         Begin MSComCtl2.DTPicker dtpAmcDate 
            Height          =   285
            Left            =   5160
            TabIndex        =   13
            ToolTipText     =   "Select AMC Date"
            Top             =   1500
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   503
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
            CustomFormat    =   "dd/MMM/yy"
            Format          =   22675459
            CurrentDate     =   36928
         End
         Begin MSComCtl2.DTPicker dtpAmcStartDate 
            Height          =   285
            Left            =   1560
            TabIndex        =   20
            ToolTipText     =   "Select AMC Start Date"
            Top             =   2760
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   503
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
            CustomFormat    =   "dd/MMM/yy"
            Format          =   22675459
            CurrentDate     =   36930
         End
         Begin MSComCtl2.DTPicker dtpAmcEndDate 
            Height          =   285
            Left            =   5160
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
            Format          =   22675459
            CurrentDate     =   36930
         End
         Begin VB.Frame fraCtlDtl 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   2175
            Left            =   -74760
            TabIndex        =   139
            Top             =   1080
            Width           =   11055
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
               Top             =   1125
               Width           =   2175
            End
            Begin VB.TextBox txtAmcValue 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   8880
               MaxLength       =   50
               TabIndex        =   46
               Tag             =   "AMC Value"
               Top             =   1125
               Width           =   2055
            End
            Begin VB.TextBox txtSitName 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1560
               MaxLength       =   50
               TabIndex        =   50
               Top             =   1755
               Width           =   2175
            End
            Begin VB.TextBox txtNoEng 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   8880
               MaxLength       =   50
               TabIndex        =   49
               Top             =   1440
               Width           =   2055
            End
            Begin VB.TextBox txtSkill 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   5040
               MaxLength       =   50
               TabIndex        =   51
               Top             =   1755
               Width           =   4800
            End
            Begin VB.TextBox txtBillingLocation 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   5040
               MaxLength       =   50
               TabIndex        =   36
               Tag             =   "Billing  Location"
               Top             =   195
               Width           =   1920
            End
            Begin VB.ComboBox cboAmc 
               Appearance      =   0  'Flat
               ForeColor       =   &H00000000&
               Height          =   315
               Left            =   1560
               Style           =   2  'Dropdown List
               TabIndex        =   47
               Tag             =   "AMC Type"
               Top             =   1425
               Width           =   2175
            End
            Begin VB.TextBox txtConfiguration 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1560
               MaxLength       =   70
               TabIndex        =   44
               Tag             =   "Configuration"
               Top             =   1125
               Width           =   2175
            End
            Begin VB.ComboBox cboProgCat 
               Height          =   315
               Left            =   8880
               Style           =   2  'Dropdown List
               TabIndex        =   40
               Tag             =   "ProduCt Category"
               Top             =   485
               Width           =   2055
            End
            Begin VB.TextBox txtPrdModel 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   8880
               TabIndex        =   43
               Tag             =   "Product Model"
               Top             =   795
               Width           =   1800
            End
            Begin VB.TextBox txtPrdMake 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   5040
               TabIndex        =   42
               Tag             =   "Make"
               Top             =   795
               Width           =   1920
            End
            Begin VB.TextBox txtPrdType 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1560
               MaxLength       =   50
               TabIndex        =   41
               Tag             =   "Product Type"
               Top             =   795
               Width           =   1920
            End
            Begin VB.TextBox txtCustDept 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1560
               MaxLength       =   50
               TabIndex        =   38
               Tag             =   "Customer Department"
               Top             =   500
               Width           =   1920
            End
            Begin VB.TextBox txtCustArea 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   8880
               MaxLength       =   50
               TabIndex        =   37
               Tag             =   "Customer Area"
               Top             =   195
               Width           =   1800
            End
            Begin VB.TextBox txtSupLoc 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1560
               MaxLength       =   50
               TabIndex        =   35
               Tag             =   "Supporting Location"
               Top             =   195
               Width           =   1920
            End
            Begin VB.TextBox txtAddress 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   5040
               MaxLength       =   200
               TabIndex        =   39
               Tag             =   "Customer Address"
               Top             =   500
               Width           =   2175
            End
            Begin VB.TextBox txtQty 
               Appearance      =   0  'Flat
               ForeColor       =   &H00FF0000&
               Height          =   285
               Left            =   5040
               MaxLength       =   4
               TabIndex        =   48
               Tag             =   "Quantity"
               Top             =   1440
               Width           =   2175
            End
            Begin VB.CommandButton cmdsubmit 
               Caption         =   "Ok"
               Height          =   255
               Left            =   9960
               Style           =   1  'Graphical
               TabIndex        =   52
               Top             =   1770
               Width           =   975
            End
            Begin VB.Label Label58 
               BackStyle       =   0  'Transparent
               Caption         =   "Machine No"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   3840
               TabIndex        =   218
               Top             =   1140
               Width           =   1095
            End
            Begin VB.Label Label57 
               BackStyle       =   0  'Transparent
               Caption         =   "AMC Value"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   7320
               TabIndex        =   217
               Top             =   1140
               Width           =   975
            End
            Begin VB.Label Label56 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Site Name"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   120
               TabIndex        =   216
               Top             =   1800
               Width           =   885
            End
            Begin VB.Label Label55 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "No. of Enginers"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   7320
               TabIndex        =   215
               Top             =   1485
               Width           =   1305
            End
            Begin VB.Label Label54 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Skill Set"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3840
               TabIndex        =   214
               Top             =   1800
               Width           =   705
            End
            Begin VB.Label lblBillLoc 
               BackStyle       =   0  'Transparent
               Caption         =   "Billing Loc."
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   3840
               TabIndex        =   213
               Top             =   210
               Width           =   1095
            End
            Begin VB.Image imgHelpBillingLoc 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   6945
               Stretch         =   -1  'True
               Top             =   195
               Width           =   255
            End
            Begin VB.Label Label39 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "AMC Type"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   120
               TabIndex        =   166
               Top             =   1485
               Width           =   870
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Configuration"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   120
               TabIndex        =   165
               Top             =   1170
               Width           =   1155
            End
            Begin VB.Image imgHelpPrdModel 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   10665
               Stretch         =   -1  'True
               Top             =   795
               Width           =   255
            End
            Begin VB.Image imgHelpPrdMake 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   6945
               Stretch         =   -1  'True
               Top             =   795
               Width           =   255
            End
            Begin VB.Image imgHelpPrdType 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   3465
               Stretch         =   -1  'True
               Top             =   795
               Width           =   255
            End
            Begin VB.Label lblCustDept 
               BackStyle       =   0  'Transparent
               Caption         =   "Customer Dept"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   120
               TabIndex        =   148
               Top             =   510
               Width           =   1455
            End
            Begin VB.Image imgHelpCustDept 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   3465
               Stretch         =   -1  'True
               Top             =   495
               Width           =   255
            End
            Begin VB.Image imgHelpCustArea 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   10665
               Stretch         =   -1  'True
               Top             =   195
               Width           =   255
            End
            Begin VB.Image imgHelpSupLOc 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   3465
               Stretch         =   -1  'True
               Top             =   195
               Width           =   255
            End
            Begin VB.Shape Shape7 
               BorderColor     =   &H00008000&
               BorderWidth     =   2
               Height          =   2025
               Left            =   15
               Top             =   120
               Width           =   11040
            End
            Begin VB.Label Label23 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Cust Address"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3840
               TabIndex        =   147
               Top             =   540
               Width           =   1140
            End
            Begin VB.Label lblSupLoc 
               BackStyle       =   0  'Transparent
               Caption         =   "Supp Location"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   120
               TabIndex        =   146
               Top             =   210
               Width           =   1335
            End
            Begin VB.Label Label19 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Quantity"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3840
               TabIndex        =   145
               Top             =   1485
               Width           =   840
            End
            Begin VB.Label lblCustArea 
               BackStyle       =   0  'Transparent
               Caption         =   "Customer Area"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   7320
               TabIndex        =   144
               Top             =   210
               Width           =   1575
            End
            Begin VB.Label Label16 
               BackStyle       =   0  'Transparent
               Caption         =   "Product Make"
               ForeColor       =   &H00000000&
               Height          =   225
               Left            =   3840
               TabIndex        =   143
               Top             =   825
               Width           =   1215
            End
            Begin VB.Label Label13 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Product Type"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   120
               TabIndex        =   142
               Top             =   840
               Width           =   1125
            End
            Begin VB.Label lblModel1 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Product Model"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   7320
               TabIndex        =   141
               Top             =   840
               Width           =   1200
            End
            Begin VB.Label Label14 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Product Category"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   7320
               TabIndex        =   140
               Top             =   540
               Width           =   1620
            End
         End
         Begin VB.Frame fraGrdDtl 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   2175
            Left            =   -74760
            TabIndex        =   149
            Top             =   1080
            Width           =   11055
            Begin MSFlexGridLib.MSFlexGrid msfDisplayDtl 
               Height          =   1815
               Left            =   120
               TabIndex        =   150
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
            Begin VB.Shape Shape8 
               BorderColor     =   &H00008000&
               BorderWidth     =   2
               Height          =   2025
               Left            =   15
               Top             =   120
               Width           =   10995
            End
         End
         Begin MSFlexGridLib.MSFlexGrid msfSundtls 
            Height          =   4335
            Left            =   -74760
            TabIndex        =   180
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
            Left            =   5160
            TabIndex        =   15
            ToolTipText     =   "Select AMC Date"
            Top             =   1800
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   503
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
            CustomFormat    =   "dd/MMM/yy"
            Format          =   22675459
            CurrentDate     =   36928
         End
         Begin VB.Label Label12 
            Caption         =   "Select All"
            Height          =   255
            Left            =   -65760
            TabIndex        =   234
            Top             =   705
            Width           =   855
         End
         Begin VB.Shape Shape4 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   465
            Left            =   6720
            Top             =   600
            Width           =   4575
         End
         Begin VB.Label lblOrgLoc 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Orig Location"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   240
            TabIndex        =   230
            Top             =   1545
            Width           =   1125
         End
         Begin VB.Image imgHelpOrgLoc 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   3585
            Stretch         =   -1  'True
            Top             =   1500
            Width           =   255
         End
         Begin VB.Shape Shape16 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   1470
            Left            =   240
            Top             =   4560
            Width           =   6375
         End
         Begin VB.Label lblReq 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H80000004&
            Caption         =   "Billing Location"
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
            Index           =   11
            Left            =   3720
            TabIndex        =   229
            Top             =   4620
            Width           =   1515
         End
         Begin VB.Label lblReq 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H80000004&
            Caption         =   "Amount"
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
            Index           =   12
            Left            =   2400
            TabIndex        =   228
            Top             =   4620
            Width           =   1365
         End
         Begin VB.Label lblReq 
            Appearance      =   0  'Flat
            BackColor       =   &H80000004&
            Caption         =   "Location"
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
            Index           =   13
            Left            =   960
            TabIndex        =   227
            Top             =   4620
            Width           =   945
            WordWrap        =   -1  'True
         End
         Begin VB.Label lblReq 
            Appearance      =   0  'Flat
            BackColor       =   &H80000004&
            Caption         =   "Sr#"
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
            Index           =   14
            Left            =   360
            TabIndex        =   226
            Top             =   4620
            Width           =   345
            WordWrap        =   -1  'True
         End
         Begin VB.Label Label49 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Billing Value"
            Height          =   195
            Left            =   3880
            TabIndex        =   207
            Top             =   2445
            Width           =   1050
         End
         Begin VB.Label Label26 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "OLSR"
            Height          =   195
            Left            =   240
            TabIndex        =   206
            Top             =   2460
            Width           =   465
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Resolution"
            Height          =   195
            Left            =   3840
            TabIndex        =   205
            Top             =   3480
            Width           =   885
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Response"
            Height          =   195
            Left            =   240
            TabIndex        =   204
            Top             =   3480
            Width           =   825
         End
         Begin VB.Shape Shape15 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   4515
            Left            =   -74880
            Top             =   1080
            Width           =   11295
         End
         Begin VB.Image imgHelpConNo 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   -66240
            Stretch         =   -1  'True
            Top             =   690
            Width           =   255
         End
         Begin VB.Image imgHelpPayMode 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   3600
            Stretch         =   -1  'True
            Top             =   2100
            Width           =   255
         End
         Begin VB.Label Label38 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "Search Customer"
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
            Left            =   6720
            TabIndex        =   164
            Top             =   1200
            Width           =   1695
         End
         Begin VB.Label Label25 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "P.M. Frequency"
            Height          =   195
            Left            =   3885
            TabIndex        =   161
            Top             =   3120
            Width           =   1305
         End
         Begin VB.Label lblReq 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H80000004&
            Caption         =   "Payment Date"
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
            Left            =   -67560
            TabIndex        =   160
            Top             =   1440
            Width           =   2355
         End
         Begin VB.Shape Shape10 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   3255
            Left            =   -74280
            Top             =   1320
            Width           =   9975
         End
         Begin VB.Label lblReq 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H80000004&
            Caption         =   "Amount"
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
            Index           =   4
            Left            =   -69360
            TabIndex        =   159
            Top             =   1440
            Width           =   915
         End
         Begin VB.Label lblReq 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H80000004&
            Caption         =   "To Date"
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
            Index           =   6
            Left            =   -71880
            TabIndex        =   158
            Top             =   1440
            Width           =   2205
         End
         Begin VB.Label lblReq 
            Appearance      =   0  'Flat
            BackColor       =   &H80000004&
            Caption         =   " Sr#"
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
            Index           =   8
            Left            =   -74160
            TabIndex        =   157
            Top             =   1440
            Width           =   465
         End
         Begin VB.Label lblReq 
            Appearance      =   0  'Flat
            BackColor       =   &H80000004&
            Caption         =   "From Date"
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
            Index           =   10
            Left            =   -73560
            TabIndex        =   156
            Top             =   1440
            Width           =   1065
            WordWrap        =   -1  'True
         End
         Begin VB.Shape Shape6 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   465
            Left            =   -72240
            Top             =   600
            Width           =   8535
         End
         Begin VB.Label lblConDate 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Installation Date"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   -72120
            TabIndex        =   138
            Top             =   735
            Width           =   1410
         End
         Begin VB.Label lblConNo 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "IC Number"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   -68760
            TabIndex        =   137
            Top             =   735
            Width           =   990
         End
         Begin VB.Shape Shape5 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   465
            Left            =   -74760
            Top             =   600
            Width           =   2415
         End
         Begin VB.Shape Shape3 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   5625
            Left            =   -74880
            Top             =   480
            Width           =   11295
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "SLA Remarks"
            Height          =   195
            Left            =   240
            TabIndex        =   136
            Top             =   4080
            Width           =   1155
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "SLA Type"
            Height          =   195
            Left            =   240
            TabIndex        =   135
            Top             =   3120
            Width           =   810
         End
         Begin VB.Label lblArea 
            AutoSize        =   -1  'True
            Caption         =   "Area Name"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   240
            TabIndex        =   134
            Top             =   1245
            Width           =   960
         End
         Begin VB.Label lblDept 
            AutoSize        =   -1  'True
            Caption         =   "Dept. / Branch"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   240
            TabIndex        =   133
            Top             =   945
            Width           =   1260
         End
         Begin VB.Shape Shape2 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   5625
            Left            =   120
            Top             =   480
            Width           =   11295
         End
         Begin VB.Label lblCustName 
            AutoSize        =   -1  'True
            Caption         =   "Cust Name"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   240
            TabIndex        =   130
            Top             =   645
            Width           =   945
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Contract Date"
            Height          =   195
            Left            =   3880
            TabIndex        =   129
            Top             =   1545
            Width           =   1230
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Contract No."
            Height          =   195
            Left            =   3880
            TabIndex        =   128
            Top             =   1245
            Width           =   1080
         End
         Begin VB.Label Label42 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "P.O. Date"
            Height          =   195
            Left            =   3880
            TabIndex        =   127
            Top             =   1845
            Width           =   825
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "P.O. Reference"
            Height          =   195
            Left            =   240
            TabIndex        =   126
            Top             =   1845
            Width           =   1350
         End
         Begin VB.Label Label43 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Expiry Date"
            Height          =   195
            Left            =   3885
            TabIndex        =   125
            Top             =   2805
            Width           =   1050
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "AMC St Date"
            Height          =   195
            Left            =   240
            TabIndex        =   124
            Top             =   2805
            Width           =   1095
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Months"
            Height          =   195
            Left            =   2760
            TabIndex        =   123
            Top             =   2805
            Width           =   645
         End
         Begin VB.Label Label21 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Payment Mode"
            Height          =   195
            Left            =   240
            TabIndex        =   122
            Top             =   2145
            Width           =   1260
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Contract Value"
            Height          =   195
            Left            =   3880
            TabIndex        =   121
            Top             =   2145
            Width           =   1290
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Remarks"
            Height          =   195
            Left            =   240
            TabIndex        =   120
            Top             =   3810
            Width           =   870
         End
         Begin VB.Image imgHelpManage 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   5280
            Stretch         =   -1  'True
            Top             =   600
            Width           =   255
         End
      End
      Begin VB.Shape Shape1 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   7050
         Left            =   120
         Top             =   105
         Width           =   11775
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   9
         Left            =   360
         TabIndex        =   118
         Top             =   6720
         Width           =   105
      End
      Begin VB.Label lblCustomer 
         AutoSize        =   -1  'True
         Caption         =   "Enquiry ID"
         Height          =   195
         Index           =   0
         Left            =   2880
         TabIndex        =   117
         Top             =   -3210
         Width           =   915
      End
      Begin VB.Label lblReq 
         AutoSize        =   -1  'True
         Caption         =   "Required"
         Height          =   195
         Index           =   0
         Left            =   480
         TabIndex        =   116
         Top             =   6840
         Width           =   765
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
         TabIndex        =   115
         Top             =   150
         Width           =   435
      End
   End
   Begin VB.Frame fraPanel 
      BorderStyle     =   0  'None
      Height          =   7335
      Left            =   0
      TabIndex        =   0
      Top             =   0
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
         Left            =   120
         TabIndex        =   102
         Top             =   375
         Width           =   11295
         Begin VB.TextBox txtCustomer 
            Appearance      =   0  'Flat
            Height          =   285
            Index           =   3
            Left            =   7830
            TabIndex        =   108
            Top             =   480
            Width           =   2265
         End
         Begin VB.CommandButton cmdGo 
            Caption         =   "Start"
            Height          =   285
            Index           =   0
            Left            =   10200
            Style           =   1  'Graphical
            TabIndex        =   107
            Top             =   150
            Width           =   1000
         End
         Begin VB.CommandButton cmdGo 
            Caption         =   "Reset"
            Height          =   285
            Index           =   1
            Left            =   10200
            Style           =   1  'Graphical
            TabIndex        =   106
            Top             =   480
            Width           =   1000
         End
         Begin VB.TextBox txtCustomer 
            Appearance      =   0  'Flat
            Height          =   285
            Index           =   2
            Left            =   5265
            TabIndex        =   105
            Top             =   480
            Width           =   2415
         End
         Begin VB.TextBox txtCustomer 
            Appearance      =   0  'Flat
            Height          =   285
            Index           =   1
            Left            =   2640
            TabIndex        =   104
            Top             =   480
            Width           =   2535
         End
         Begin VB.TextBox txtCustomer 
            Appearance      =   0  'Flat
            Height          =   285
            Index           =   0
            Left            =   120
            TabIndex        =   103
            Top             =   480
            Width           =   2415
         End
         Begin VB.Label lblCutomer 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Customer Area"
            Height          =   195
            Index           =   7
            Left            =   7830
            TabIndex        =   112
            Top             =   240
            Width           =   1305
         End
         Begin VB.Label lblCutomer 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Contract No"
            Height          =   195
            Index           =   6
            Left            =   5385
            TabIndex        =   111
            Top             =   240
            Width           =   1020
         End
         Begin VB.Label lblCutomer 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Contract Date"
            Height          =   195
            Index           =   5
            Left            =   2730
            TabIndex        =   110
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
            TabIndex        =   109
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
         TabIndex        =   93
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
         TabIndex        =   113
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
         TabIndex        =   101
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
'Dim intSrNo As Integer

'Private Sub cboContractNo_Click()
'    If cboContractNo <> "" Then Call doLoadOldRecord
'End Sub

Private Function doLoadOldRecord()
Dim adrsRecord As New ADODB.Recordset
Dim adrsarea As New ADODB.Recordset
Dim adrsDept As New ADODB.Recordset
Dim strsql As String
Dim iLoop As Integer

If optW2A = True Then

   strsql = " Select  b.D_WarrantyEndDate,b.n_recordid,b.N_ICConfigNo,c.t_flag ,c.t_vendorname," & _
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
               
                               
               .Row = iLoop
               .Col = 0
'               Set .CellPicture = LoadPicture(App.Path & "\PIC\Help.bmp")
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
        " Tbl_Amc_Header as a, Tbl_Amc_Detail as b, " & _
        " Tbl_machine_model as c   Where   a.n_recordid = b.n_recordid  AND   " & _
        " b.T_MachineModel = c.n_recordid AND  a.T_AMCContractNumber='" & txtConNo & "'"
   strsql = strsql & "  UNION  "
    
   strsql = strsql & " Select a.D_AMCExpiryDate,a.n_recordid,b.N_AmcConfigSNo,'' as t_flag,'' as t_vendorname," & _
        " '' as t_machinemodelname,b.T_Configuration,b.T_Machinenumber,b.T_OriginatingAName," & _
        " b.T_HostId,b.T_SupportingAName ,b.T_CustAddr,b.T_AreaCode," & _
        " b.T_BillLocation,b.T_BillLocationCode,b.N_NoEngineer,b.T_SiteName,b.T_Skillset," & _
        " b.N_AMCValue, b.T_DeptCode,b.T_Contracttype,'' as t_mtype ,b.T_conflag,b.T_MachineModel" & _
        " From  Tbl_Amc_Header as a, Tbl_Amc_Detail as b  Where  " & _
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
                 
               .Row = iLoop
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

Private Sub cboAmc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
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
       txtLoc(0) = udtsourceInfo.strSourceName
       txtLoc(0).Tag = udtsourceInfo.strSourceID
       txtBillLoc(0) = udtsourceInfo.strSourceName
       txtBillLoc(0).Tag = udtsourceInfo.strSourceID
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
    txtprdtyp = ""
    txtPrdMak = ""
    txtPrdMdl = ""
    txtConfig = ""
    lblModel2.Tag = ""
End Sub

Private Sub cboProdDtlCat_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
    If KeyCode = 46 Then cboProdDtlCat.ListIndex = -1
End Sub

Private Sub cboProgCat_Click()
    txtPrdType = ""
    txtPrdMake = ""
    txtPrdModel = ""
    lblModel1.Tag = ""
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
            strMode = "INSERT"
            fraAMCType.Visible = True
            txtOrgLoc = udtsourceInfo.strSourceName
            lblOrgLoc.Tag = udtsourceInfo.strSourceID
            txtSupLoc = udtsourceInfo.strSourceName
            Call doAssignServerDate
            If txtsearch.Enabled = True Then txtsearch.SetFocus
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
        
       Case 2
            strMode = "DELETE"
            If lvwAmc.SelectedItem Is Nothing Then Exit Sub
            strMsg = MsgBox("Contract No :- " & lvwAmc.SelectedItem.SubItems(4) & vbCrLf & "Do You Want To Delete The Record", vbYesNo, "CSMS")
                
            If strMsg = vbYes Then Call doDeleterecord
        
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
    
    strsql = " Delete from Tbl_Amc_Detail Where n_recordid in (Select n_recordid from " & _
             " Tbl_Amc_Header Where T_AMCContractNumber = '" & strNo & "' )"
    Call doSqlDelete(strsql)
    
    strsql = " Delete from Tbl_AMC_Billing Where n_recordid in (Select n_recordid from " & _
             " Tbl_Amc_Header Where T_AMCContractNumber = '" & strNo & "' )"
    Call doSqlDelete(strsql)
    
    strsql = "Delete from Tbl_Amc_Header where T_AMCContractNumber = '" & strNo & "' "
    Call doSqlDelete(strsql)
    
    Call doMsgDisplay("ASSL2026")
    Call doLoadData("SeverDate")
End Function

Private Function doAssignServerDate()
    dtpAmcDate.Value = glblServerDate
    dtpAmcStartDate = glblServerDate
'    dtpOeDate = glblServerDate
End Function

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

Private Function doValidateContract() As Boolean
Dim adrsVal As New ADODB.Recordset
Dim strsql As String

    strsql = " Select * from Tbl_Amc_Detail as a,Tbl_Amc_Header as b Where a.T_conflag='CON' " & _
             " AND a.n_recordid = b.n_recordid AND b.T_AMCContractNumber = '" & lvwAmc.SelectedItem.SubItems(4) & "'"
    Call doSqlSelect(strsql, adrsVal)
    If adrsVal.RecordCount > 0 Then
       Call doMsgDisplay("ASSL9999", "Cannot Modify - Some Record Are Converted")
       doValidateContract = False
       Exit Function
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

    strConNo = lvwAmc.SelectedItem.SubItems(4)
    'Loading The Header
    strsql = " Select a.n_recordid,a.T_AMCContractNumber,a.D_AMCContractDate,a.T_CustCode," & _
        " a.T_AreaCode,a.T_DeptCode,a.T_POReference,a.D_PODate,a.D_AMCStartDate," & _
        " a.D_AMCExpiryDate,a.N_AMCContractValue,a.N_AMCPeriod,(a.N_BillType + ' - ' + e.T_BillDesc) as billtype, " & _
        " a.T_SLAType,a.T_PMFrequency,a.T_Remarks,a.T_SLARemarks,a.T_response,a.T_resolution," & _
        " a.T_Conversiontype,a.T_OlsrFlag,a.N_BillAmount,a.T_OriginatingAName,a.T_OriginatingAreaCode," & _
        " b.T_CustName,c.T_AreaName,d.T_DeptName FROM Tbl_Amc_Header as a,tbl_CustName as b, " & _
        " tbl_CustArea as c,tbl_CustDept as d,Tbl_billing_type as e WHERE a.T_CustCode = b.T_CustCode  " & _
        " AND  a.T_AreaCode = c.T_AreaCode  AND  a.T_DeptCode = d.T_DeptCode  AND  " & _
        " a.N_BillType=e.T_BillType AND a.T_AMCContractNumber = '" & strConNo & "'"
        
    
    Call doSqlSelect(strsql, adrsHeader)
    
    'Loading The Detail
    strsql = " Select a.N_AmcConfigSNo,a.n_recordid,a.N_Conversionrecordid,a.N_ConfigSno," & _
        " a.T_Conversiontype,a.T_Contracttype,a.T_Olsr,a.T_MachineModel,a.T_Machinenumber, " & _
        " a.T_Configuration,a.T_OriginatingAName,a.T_SupportingAName,a.T_CustAddr, " & _
        " a.T_AreaCode,a.T_DeptCode,a.T_RenewalFlag,a.T_OlsrFlag,a.T_conflag,a.D_Condate," & _
        " a.N_NoEngineer,a.T_SiteName,a.N_AMCValue,a.T_BillLocation,a.T_BillLocationCode," & _
        " a.T_Skillset,d.t_mtype,d.t_vendorname,d.t_flag ,d.T_MachineModelname, a.T_HostId  FROM   " & _
        " Tbl_Amc_Detail as a,Tbl_machine_model as d," & _
        " Tbl_Amc_Header as e  Where  e.T_AMCContractNumber = '" & strConNo & "'  AND " & _
        " a.n_recordid = e.n_recordid AND  a.T_MachineModel = d.n_recordid  " & _
        " ORDER BY  a.N_AmcConfigSNo  "
    strsql = strsql & " UNION  "
    strsql = strsql & " Select a.N_AmcConfigSNo,a.n_recordid,a.N_Conversionrecordid,a.N_ConfigSno," & _
        " a.T_Conversiontype,a.T_Contracttype,a.T_Olsr,a.T_MachineModel,a.T_Machinenumber, " & _
        " a.T_Configuration,a.T_OriginatingAName,a.T_SupportingAName,a.T_CustAddr, " & _
        " a.T_AreaCode,a.T_DeptCode,a.T_RenewalFlag,a.T_OlsrFlag,a.T_conflag,a.D_Condate," & _
        " a.N_NoEngineer,a.T_SiteName,a.N_AMCValue,a.T_BillLocation,a.T_BillLocationCode," & _
        " a.T_Skillset,'' as t_mtype,'' as t_vendorname,'' as t_flag,'' as T_MachineModelname, a.T_HostId    FROM   " & _
        " Tbl_Amc_Detail as a,Tbl_Amc_Header as e " & _
        " Where  e.T_AMCContractNumber = '" & strConNo & "' AND a.n_recordid = e.n_recordid " & _
        " AND (a.T_MachineModel = '' OR  a.T_MachineModel Is Null)  " & _
        " ORDER BY  a.N_AmcConfigSNo  "


    Call doSqlSelect(strsql, adrsDtls)
    
    'Loading Billing Details
    strsql = " Select a.N_BillingNo,a.n_recordid,a.D_From,a.D_To,a.N_Amount,a.D_DueDate FROM " & _
        " Tbl_AMC_Billing as a ,Tbl_Amc_Header as b Where  b.T_AMCContractNumber = '" & strConNo & "' " & _
        " AND a.n_recordid = b.n_recordid ORDER BY  a.N_BillingNo  "

    Call doSqlSelect(strsql, adrsBill)
    
    strsql = " Select a.N_AmcConfigSNo,a.n_recordid,a.T_ServiceType,a.D_AMCStartDate," & _
             " a.D_AMCExpiryDate,a.N_AMCPeriod,d.T_MachineModelname,b.T_Machinenumber, " & _
             " b.T_HostId  FROM tbl_Amc_Sun as a,Tbl_Amc_Detail as b, " & _
             " Tbl_Amc_Header as c,Tbl_machine_model as d   Where  c.T_AMCContractNumber ='" & strConNo & "'  AND " & _
             " c.n_recordid = b.n_recordid AND  a.n_recordid = b.n_recordid AND  " & _
             " a.N_AmcConfigSNo = b.N_AmcConfigSNo And b.T_MachineModel = d.n_recordid ORDER BY  a.N_AmcConfigSNo "
    
    Call doSqlSelect(strsql, adrsSun)
    
    If adrsHeader.RecordCount > 0 Then
       adrsHeader.MoveFirst
       If adrsHeader("n_recordid") <> "" Then txtAmcContractNumber.Tag = adrsHeader("n_recordid")
       txtAmcContractNumber = strConNo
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
       If adrsHeader("N_AMCPeriod") <> "" Then txtNoOfMonths = adrsHeader("N_AMCPeriod")
       If adrsHeader("BillType") <> "" Then txtPayMode = adrsHeader("BillType")
       If adrsHeader("T_SLAType") <> "" Then
          If adrsHeader("T_SLAType") = "N" Then cboSlaType.ListIndex = 0
          If adrsHeader("T_SLAType") = "S" Then cboSlaType.ListIndex = 1
       End If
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
       
       If adrsHeader("T_response") <> "" Then cboResponse = adrsHeader("T_response") Else cboResponse.ListIndex = -1
       If adrsHeader("T_resolution") <> "" Then cboResolution = adrsHeader("T_resolution") Else cboResolution.ListIndex = -1
       
       If adrsHeader("T_OriginatingAName") <> "" Then txtOrgLoc = adrsHeader("T_OriginatingAName")
       If adrsHeader("T_OriginatingAreaCode") <> "" Then lblOrgLoc.Tag = adrsHeader("T_OriginatingAreaCode")
       
       If adrsHeader("T_Conversiontype") <> "" Then
          If adrsHeader("T_Conversiontype") = "New" Then optNew.Value = True
          If adrsHeader("T_Conversiontype") = "W2S" Then optW2A.Value = True
          If adrsHeader("T_Conversiontype") = "S2S" Then optA2A.Value = True
       End If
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
                 
                 If adrsDtls("T_OriginatingAName") <> "" Then .TextMatrix(iLoop, 10) = adrsDtls("T_OriginatingAName")
                 If adrsDtls("T_SupportingAName") <> "" Then .TextMatrix(iLoop, 11) = adrsDtls("T_SupportingAName")
                 If adrsDtls("T_CustAddr") <> "" Then .TextMatrix(iLoop, 12) = adrsDtls("T_CustAddr")
                 If adrsDtls("T_RenewalFlag") <> "" Then .TextMatrix(iLoop, 13) = adrsDtls("T_RenewalFlag")
''                 If adrsDtls("T_AreaName") <> "" Then .TextMatrix(iLoop, 14) = adrsDtls("T_AreaName")
                 
                 If adrsDtls("t_flag") <> "" Then
                   If adrsDtls("t_flag") = "M" Then .TextMatrix(iLoop, 16) = "Machine"
                   If adrsDtls("t_flag") = "P" Then .TextMatrix(iLoop, 16) = "Peripheral"
                   If adrsDtls("t_flag") = "S" Then .TextMatrix(iLoop, 16) = "Software"
                   If adrsDtls("t_flag") = "N" Then .TextMatrix(iLoop, 16) = "Network"
                   '.TextMatrix(iLoop, 16) = cboProgCat
                 End If

                 If adrsDtls("T_AreaCode") <> "" Then
                    .TextMatrix(iLoop, 17) = adrsDtls("T_AreaCode")
                    strsql = " Select T_AreaName from tbl_CustArea  where T_AreaCode  ='" & adrsDtls("T_AreaCode") & "'"
                    Call doSqlSelect(strsql, adrsDept)
                    If adrsDept.RecordCount > 0 Then
                       If adrsDept("T_AreaName") <> "" Then .TextMatrix(iLoop, 14) = adrsDept("T_AreaName")
                    End If
                 End If
                    
                 If adrsDtls("T_DeptCode") <> "" Then
                    .TextMatrix(iLoop, 18) = adrsDtls("T_DeptCode")
                    strsql = " Select T_DeptName from tbl_CustDept  where T_DeptCode  ='" & adrsDtls("T_DeptCode") & "'"
                    Call doSqlSelect(strsql, adrsDept)
                    If adrsDept.RecordCount > 0 Then
                       If adrsDept("T_DeptName") <> "" Then .TextMatrix(iLoop, 15) = adrsDept("T_DeptName")
                    End If
                 End If
                 If adrsDtls("N_ConfigSno") <> "" Then .TextMatrix(iLoop, 19) = adrsDtls("N_ConfigSno")
                 If adrsDtls("T_HostId") <> "" Then .TextMatrix(iLoop, 21) = adrsDtls("T_HostId")
                 
                 If adrsDtls("T_BillLocation") <> "" Then .TextMatrix(iLoop, 22) = adrsDtls("T_BillLocation")
                 If adrsDtls("T_BillLocationCode") <> "" Then .TextMatrix(iLoop, 23) = adrsDtls("T_BillLocationCode")
                 If adrsDtls("N_NoEngineer") <> "" Then .TextMatrix(iLoop, 24) = adrsDtls("N_NoEngineer")
                 If adrsDtls("T_SiteName") <> "" Then .TextMatrix(iLoop, 25) = adrsDtls("T_SiteName")
                 If adrsDtls("T_Skillset") <> "" Then .TextMatrix(iLoop, 26) = adrsDtls("T_Skillset")
                 If adrsDtls("N_AMCValue") <> "" Then .TextMatrix(iLoop, 27) = adrsDtls("N_AMCValue")
                 If adrsDtls("T_MachineModel") <> "" Then .TextMatrix(iLoop, 28) = adrsDtls("T_MachineModel")
                                          
                        
                 .Row = iLoop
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
           If adrsBill("N_BillingNo") <> "" Then txtBillSNo(iLoop) = adrsBill("N_BillingNo")
           If adrsBill("D_From") <> "" Then txtFrDate(iLoop) = Format(adrsBill("D_From"), glblDateFormat)
           If adrsBill("D_To") <> "" Then txtTodate(iLoop) = Format(adrsBill("D_To"), glblDateFormat)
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
             " From tbl_Amc_LocBill Where n_recordid=" & txtAmcContractNumber.Tag & " " & _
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

Set adrsLocBill = Nothing
Set adrsHeader = Nothing
Set adrsDtls = Nothing
Set adrsBill = Nothing
Set adrsSun = Nothing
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
         .Row = .Rows - 1
         .Col = 2
'         Set msfEntryDtl.CellPicture = LoadPicture(App.Path & "\PIC\Help.bmp")
         Set msfEntryDtl.CellPicture = mdifrmCSMS.imlClaspAction.ListImages("HelpDtl").Picture
         
    End With
End Function


Private Sub cmdCancel_Click()
    fraAMCType.Visible = False
    Call doRemoveCntrl
    Call doDelLocCntrl
'    Call doRemoveSunCntrl
    If strMode = "VIEW" Then Call doUnlockme
    msfEntryDtl.Rows = 1
    msfDisplayDtl.Rows = 1
    msfDelDtls.Rows = 1
    msfSundtls.Rows = 1
End Sub

Private Sub cmdCancelModify_Click()
    Call doUnlockfrm(Me)
    fraModify.Visible = False
    SSTAmc.Enabled = True
End Sub

Private Sub cmdInsert_Click()
    Call dofrmPosition(frmNewCustomer, "MN103")
End Sub

Private Sub cmdok_Click()
Dim dblAmount As Double
Dim dblLocAmount As Double
Dim dblAmcAmount As Double
Dim iLoop As Integer
Dim jLoop As Integer

    
    dblAmount = 0
    If getformValidate(Me, txtCustomerName, txtOrgLoc, txtPayMode, txtContractValue, cboOLSR, txtBillValue, txtNoOfMonths) = False Then
       SSTAmc.Tab = 0
       Exit Sub
    End If
       
    If msfEntryDtl.Rows > 1 Then
       For iLoop = 1 To msfEntryDtl.Rows - 1
           If (msfEntryDtl.TextMatrix(iLoop, 11) <> udtsourceInfo.strSourceName And txtOrgLoc <> udtsourceInfo.strSourceName) Then
              Call doMsgDisplay("ASSL9999", "Originating Location Should Be " & udtsourceInfo.strSourceName)
              SSTAmc.Tab = 0
              If txtOrgLoc.Enabled = True Then txtOrgLoc.SetFocus
              Exit Sub
           End If
       Next iLoop
    End If
    
    If Trim(txtOrgLoc) = udtsourceInfo.strSourceName Then
        For iLoop = 0 To txtLoc.count - 1
            If Trim(txtLoc(iLoop)) = "" Then
               Call doMsgDisplay("ASSL2009", "Location", "Empty")
               If txtLoc(iLoop).Enabled = True Then txtLoc(iLoop).SetFocus
               Exit Sub
            ElseIf Trim(txtAmt(iLoop)) = "" Then
               Call doMsgDisplay("ASSL2009", "Amount", "Empty")
               If txtAmt(iLoop).Enabled = True Then txtAmt(iLoop).SetFocus
               Exit Sub
            ElseIf Trim(txtBillLoc(iLoop)) = "" Then
               Call doMsgDisplay("ASSL2009", "Billing Location", "Empty")
               If txtBillLoc(iLoop).Enabled = True Then txtBillLoc(iLoop).SetFocus
               Exit Sub
            End If
        Next iLoop
    End If
    
    dblLocAmount = 0
    If Trim(txtOrgLoc) = udtsourceInfo.strSourceName Then
        For iLoop = 0 To txtLoc.count - 1
            dblLocAmount = dblLocAmount + Val(txtAmt(iLoop))
        Next iLoop
    
        If dblLocAmount < Val(txtContractValue) Then
           Call doMsgDisplay("ASSL9999", "Total Amount Should Be Equal To Contract Amount")
           If txtAmt(txtAmt.count - 1).Enabled = True Then txtAmt(txtAmt.count - 1).SetFocus
           Exit Sub
        End If
    End If
    
    If msfEntryDtl.Rows = 1 Then
       Call doMsgDisplay("ASSL9999", "Enter The Machine Details")
       SSTAmc.Tab = 1
       Exit Sub
    End If
    
    For iLoop = 1 To msfEntryDtl.Rows - 1
        If Trim(msfEntryDtl.TextMatrix(iLoop, 22)) = "" Then
           Call doMsgDisplay("ASSL9999", "Enter The Billing Location Of Record " & iLoop)
           Exit Sub
        ElseIf Trim(msfEntryDtl.TextMatrix(iLoop, 27)) = "" Then
           Call doMsgDisplay("ASSL9999", "Enter The AMC Value Of Record " & iLoop)
           Exit Sub
        End If
    Next iLoop
    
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

    If Mid(txtPayMode, 1, 2) = "PP" Then
       For iLoop = 0 To txtFrDate.count - 1
           If Trim(txtFrDate(iLoop)) = "" Then
              Call doMsgDisplay("ASSL2025", "From Date")
              SSTAmc.Tab = 2
              If txtFrDate(iLoop).Enabled = True Then txtTodate(iLoop).SetFocus
              Exit Sub
           ElseIf Trim(txtTodate(iLoop)) = "" Then
              Call doMsgDisplay("ASSL2025", "To Date")
              SSTAmc.Tab = 2
              If txtTodate(iLoop).Enabled = True Then txtTodate(iLoop).SetFocus
              Exit Sub
           ElseIf Trim(txtAmount(iLoop)) = "" Then
              Call doMsgDisplay("ASSL2025", "Amount ")
              SSTAmc.Tab = 2
              If txtAmount(iLoop).Enabled = True Then txtAmount(iLoop).SetFocus
              Exit Sub
           ElseIf Trim(txtPayDate(iLoop)) = "" Then
              Call doMsgDisplay("ASSL2025", "Payment Date ")
              SSTAmc.Tab = 2
              If txtPayDate(iLoop).Enabled = True Then txtPayDate(iLoop).SetFocus
              Exit Sub
           End If
           dblAmount = dblAmount + Val(txtAmount(iLoop))
        Next iLoop
        If Val(txtBillValue) > dblAmount Then
           Call doMsgDisplay("ASSL9999", "Total Amount Should Be Equal To " & Val(txtBillValue))
           If txtAmount(txtAmount.count - 1).Enabled = True Then txtAmount(txtAmount.count - 1).SetFocus
           Exit Sub
        End If
        If Format(txtTodate(txtAmount.count - 1), glblDateFormat) <> Format(dtpAmcEndDate, glblDateFormat) Then
           Call doMsgDisplay("ASSL9999", "Max Date Should Be Equal To " & Format(dtpAmcEndDate, glblDateFormat))
           If txtTodate(txtAmount.count - 1).Enabled = True Then txtTodate(txtAmount.count - 1).SetFocus
           Exit Sub
        End If
    End If
    
    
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
Dim iLoop As Integer
Dim strsql As String
Dim strSlaType As String
Dim strOlsrFlag As String
Dim strConFlag As String
Dim strTypeFlag As String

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
                 strsql = " Update  Tbl_Amc_Detail Set T_conflag ='N' ,T_year = '" & Year(glblServerDate) & "', " & _
                    " D_Condate = Null " & _
                    " Where  n_recordid = " & Val(msfDelDtls.TextMatrix(iLoop, 0)) & " AND " & _
                    " N_AmcConfigSNo = " & Val(msfDelDtls.TextMatrix(iLoop, 1)) & " "
                 Call doSqlUpdate(strsql)
                     
                 strsql = " Update  Tbl_Amc_Header Set D_updateddate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & "," & _
                    " T_year = '" & Year(glblServerDate) & "'  Where  " & _
                    " n_recordid = " & Val(msfDelDtls.TextMatrix(iLoop, 0)) & ""
                 Call doSqlUpdate(strsql)
                     
                  'In Case of W2S Update amc Table
              ElseIf msfDelDtls.TextMatrix(iLoop, 2) = "W2S" Then
                 strsql = " Update  Tbl_installation_OldConfiguration Set T_conflag ='N' ,T_year = '" & Year(glblServerDate) & "', " & _
                    " D_condate = Null " & _
                    " Where  n_recordid = " & Val(msfDelDtls.TextMatrix(iLoop, 0)) & " AND " & _
                    " N_ICConfigNo = " & Val(msfDelDtls.TextMatrix(iLoop, 1)) & " "
                 Call doSqlUpdate(strsql)
                
                 strsql = " Update  Tbl_installation Set D_updateddate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & "," & _
                    " T_year = '" & Year(glblServerDate) & "'  Where  " & _
                    " n_recordid = " & Val(msfDelDtls.TextMatrix(iLoop, 0)) & ""
                 Call doSqlUpdate(strsql)
              End If
          Next iLoop
       End If
       strsql = " Delete From Tbl_Amc_Detail Where n_recordid =" & Val(txtAmcContractNumber.Tag) & ""
       Call doSqlDelete(strsql)
       
       strsql = " Delete From Tbl_Amc_Header Where n_recordid =" & Val(txtAmcContractNumber.Tag) & ""
       Call doSqlDelete(strsql)
       
       strsql = " Delete From Tbl_AMC_Billing Where n_recordid =" & Val(txtAmcContractNumber.Tag) & ""
       Call doSqlDelete(strsql)
       
       strsql = " Delete From tbl_Amc_LocBill Where n_recordid =" & Val(txtAmcContractNumber.Tag) & ""
       Call doSqlDelete(strsql)
              
       strsql = " Delete From tbl_Amc_Sun Where n_recordid =" & Val(txtAmcContractNumber.Tag) & ""
       Call doSqlDelete(strsql)
       
    End If
    strsql = " Insert InTo Tbl_Amc_Header (n_recordid,T_AMCContractNumber,D_AMCContractDate," & _
             " T_CustCode,T_AreaCode,T_DeptCode,T_CustName,T_AreaName,T_DeptName," & _
             " T_POReference,D_AMCStartDate," & _
             " D_AMCExpiryDate,N_AMCContractValue,N_AMCPeriod,N_BillType,T_SLAType," & _
             " T_PMFrequency,T_Conversiontype,T_Remarks,T_SLARemarks,T_response,T_resolution,D_updateddate, " & _
             " T_OlsrFlag,N_BillAmount,T_OriginatingAName,T_OriginatingAreaCode "
    If Trim(txtPOReference) <> "" Then strsql = strsql & ",D_PODate "
    strsql = strsql & ",T_sourceid ,T_year )  VALUES (" & txtAmcContractNumber.Tag & "," & _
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
    strsql = strsql & ",'" & udtsourceInfo.strSourceID & "','" & Year(glblServerDate) & "')"
    
    If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER

    For iLoop = 1 To msfEntryDtl.Rows - 1
             
        If msfEntryDtl.TextMatrix(iLoop, 10) = msfEntryDtl.TextMatrix(iLoop, 11) Then strOlsrFlag = "1"
        If msfEntryDtl.TextMatrix(iLoop, 10) <> msfEntryDtl.TextMatrix(iLoop, 11) Then strOlsrFlag = "2"
           
    
        strsql = " Insert InTo Tbl_Amc_Detail ( N_AmcConfigSNo,n_recordid,N_Conversionrecordid," & _
             " N_ConfigSno,T_Conversiontype,T_Contracttype,T_Olsr,T_MachineModel," & _
             " T_Machinenumber,T_Configuration,T_OriginatingAName,T_OriginatingAreaCode,T_SupportingAName," & _
             " T_CustAddr,T_AreaCode,T_DeptCode,T_RenewalFlag,T_OlsrFlag,T_conflag,T_sourceid," & _
             " T_year,T_HostId,N_NoEngineer,T_SiteName,N_AMCValue,T_BillLocation," & _
             " T_BillLocationCode,T_Skillset ) VALUES  (" & iLoop & "," & _
             " " & txtAmcContractNumber.Tag & ", " & _
             " " & Val(msfEntryDtl.TextMatrix(iLoop, 1)) & ", " & _
             " " & Val(msfEntryDtl.TextMatrix(iLoop, 19)) & ", " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 3) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 4) & "', " & _
             " 'N', '" & msfEntryDtl.TextMatrix(iLoop, 28) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 9) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 8) & "', " & _
             " '" & txtOrgLoc & "', '" & lblOrgLoc.Tag & "'," & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 11) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 12) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 17) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 18) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 13) & "','" & strOlsrFlag & "'," & _
             " 'N','" & udtsourceInfo.strSourceID & "','" & Year(glblServerDate) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 21) & "' , " & Val(msfEntryDtl.TextMatrix(iLoop, 24)) & " ," & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 25) & "' , " & msfEntryDtl.TextMatrix(iLoop, 27) & " ," & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 22) & "' , '" & msfEntryDtl.TextMatrix(iLoop, 23) & "' ," & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 26) & "')"
        
         
        If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER
        
        'In Case Of A2A Update Installation Table
        If msfEntryDtl.TextMatrix(iLoop, 3) = "S2S" Then
           strsql = " Update  Tbl_Amc_Detail Set T_conflag ='CON' ,T_year = '" & Year(glblServerDate) & "', " & _
                    " D_Condate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " " & _
                    " Where  n_recordid = " & Val(msfEntryDtl.TextMatrix(iLoop, 1)) & " AND " & _
                    " N_AmcConfigSNo = " & Val(msfEntryDtl.TextMatrix(iLoop, 19)) & " "
           Call doSqlUpdate(strsql)
           
           strsql = " Update  Tbl_Amc_Header set D_updateddate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & "," & _
                    " T_year = '" & Year(glblServerDate) & "'  Where  " & _
                    " n_recordid = " & Val(msfEntryDtl.TextMatrix(iLoop, 1)) & ""
           Call doSqlUpdate(strsql)
           
        'In Case of W2S Update amc Table
        ElseIf msfEntryDtl.TextMatrix(iLoop, 3) = "W2S" Then
            strsql = " Update  Tbl_installation_OldConfiguration Set T_conflag ='CON' ,T_year = '" & Year(glblServerDate) & "', " & _
                     " D_condate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " " & _
                     " Where  n_recordid = " & Val(msfEntryDtl.TextMatrix(iLoop, 1)) & " AND " & _
                     " N_ICConfigNo = " & Val(msfEntryDtl.TextMatrix(iLoop, 19)) & " "
            Call doSqlUpdate(strsql)
            
            strsql = " Update  Tbl_installation set D_updateddate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & "," & _
                    " T_year = '" & Year(glblServerDate) & "'  Where  " & _
                    " n_recordid = " & Val(msfEntryDtl.TextMatrix(iLoop, 1)) & ""
            Call doSqlUpdate(strsql)
        
        End If
    Next iLoop
    
    If Trim(txtFrDate(0)) <> "" Then
       For iLoop = 0 To txtBillSNo.count - 1
           strsql = " Insert InTo Tbl_AMC_Billing (N_BillingNo,n_recordid,D_From,D_To,D_DueDate," & _
                 " N_Amount,T_sourceid, T_year ) VALUES (" & txtBillSNo(iLoop) & "," & txtAmcContractNumber.Tag & ", " & _
                 " " & glblDateConnect & Format(txtFrDate(iLoop), glblDateFormat) & glblDateConnect & " ," & _
                 " " & glblDateConnect & Format(txtTodate(iLoop), glblDateFormat) & glblDateConnect & " ," & _
                 " " & glblDateConnect & Format(txtPayDate(iLoop), glblDateFormat) & glblDateConnect & " ," & _
                 " " & Val(txtAmount(iLoop)) & ",'" & udtsourceInfo.strSourceID & "','" & Year(glblServerDate) & "')"
           If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER
        
       Next iLoop
    End If
        
    If Trim(txtLoc(0)) <> "" Then
       For iLoop = 0 To txtLoc.count - 1
            strsql = " Insert InTo tbl_Amc_LocBill (n_recordid,n_srno,T_Location,T_LocCode," & _
                 " N_BillAmt,T_BillLocation,T_BillLocationCode,T_sourceid,T_year) VALUES " & _
                 " (" & txtAmcContractNumber.Tag & "," & txtLocNo(iLoop).Tag & ", " & _
                 " '" & txtLoc(iLoop) & "', '" & txtLoc(iLoop).Tag & "'," & txtAmt(iLoop) & "," & _
                 " '" & txtBillLoc(iLoop) & "','" & txtBillLoc(iLoop).Tag & "'," & _
                 " '" & udtsourceInfo.strSourceID & "','" & Year(glblServerDate) & "')"
    
            If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER
       Next iLoop
    End If
    
    If msfSundtls.Rows > 1 Then
       For iLoop = 1 To msfSundtls.Rows - 1
           strsql = " Insert InTo tbl_Amc_Sun (N_srno,N_AmcConfigSNo,n_recordid,T_ServiceType," & _
                    " D_AMCStartDate,D_AMCExpiryDate,N_AMCPeriod ,T_sourceid,T_year)" & _
                    " VALUES  (" & iLoop & "," & msfSundtls.TextMatrix(iLoop, 1) & ", " & _
                    " " & Val(txtAmcContractNumber.Tag) & ",'" & msfSundtls.TextMatrix(iLoop, 6) & "'," & _
                    " " & glblDateConnect & Format(msfSundtls.TextMatrix(iLoop, 7), glblDateFormat) & glblDateConnect & " ," & _
                    " " & glblDateConnect & Format(msfSundtls.TextMatrix(iLoop, 9), glblDateFormat) & glblDateConnect & " ," & _
                    " " & msfSundtls.TextMatrix(iLoop, 8) & ",'" & udtsourceInfo.strSourceID & "','" & Year(glblServerDate) & "') "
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
    
    If getformValidate(Me, txtSupArea, txtBillingArea, txtCustAdd) = False Then Exit Sub
'    txtCustDept,
    If (cboProdDtlCat <> "") Then
       If getformValidate(Me, cboProdDtlCat, txtprdtyp, txtPrdMak, txtPrdMdl) = False Then Exit Sub
    End If
    If getformValidate(Me, txtAMCVal, cboAmcType) = False Then Exit Sub
    
    If (txtOrgLoc <> udtsourceInfo.strSourceName And txtSupArea <> udtsourceInfo.strSourceName) Then
       Call doMsgDisplay("ASSL9999", "Either Originating Location Or Supporting Location Should Be " & udtsourceInfo.strSourceName)
       If txtSupArea.Enabled = True Then txtSupArea.SetFocus
       Exit Sub
    End If
    
    Call doModifyFlex
    Call doUnlockfrm(Me)
    fraModify.Visible = False
    SSTAmc.Enabled = True
End Sub

Private Sub cmdsubmit_Click()

    If getformValidate(Me, txtCustomerName, txtOrgLoc, txtPayMode, txtContractValue, cboOLSR, txtBillValue, txtNoOfMonths) = False Then
       SSTAmc.Tab = 0
       Exit Sub
    End If
    
    If getformValidate(Me, txtSupLoc, txtBillingLocation, txtAddress) = False Then Exit Sub
    'txtCustDept,
    If (cboProgCat <> "") Then
       If getformValidate(Me, cboProgCat, txtPrdType, txtPrdMake, txtPrdModel) = False Then Exit Sub
    End If
    If getformValidate(Me, txtAmcValue, cboAmc, txtQty) = False Then Exit Sub
           
    If (txtOrgLoc <> udtsourceInfo.strSourceName And txtSupLoc <> udtsourceInfo.strSourceName) Then
       Call doMsgDisplay("ASSL9999", "Either Originating Location Or Supporting Location Should Be " & udtsourceInfo.strSourceName)
       If txtSupLoc.Enabled = True Then txtSupLoc.SetFocus
       Exit Sub
    End If
    
    If txtOrgLoc = udtsourceInfo.strSourceName Then
       If Val(txtContractValue) < Val(txtQty) * Val(txtAmcValue) Then
          Call doMsgDisplay("ASSL2021", "Total Amount ", " Contract Value")
          If txtAmcValue.Enabled = True Then txtAmcValue.SetFocus
          Exit Sub
       End If
    Else
       If Val(txtBillValue) < Val(txtQty) * Val(txtAmcValue) Then
          Call doMsgDisplay("ASSL2021", "Total Amount ", " Billing Amount")
          If txtAmcValue.Enabled = True Then txtAmcValue.SetFocus
          Exit Sub
       End If
    End If
    
    Call doAddFlexGrid
'    If UCase(Trim(txtPrdMake)) = "SUN" Then Call doAssignSun
    Call doCleartext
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
    txtPrdType = ""
    txtPrdMake = ""
    txtPrdModel = ""
    txtConfiguration = ""
'    txtOrgLoc = ""
'    txtSupLoc = ""
'    txtAddress = ""
'    txtCustArea = ""
'    txtCustDept = ""
    txtQty = ""
'    lblCustArea.Tag = ""
'    lblCustDept.Tag = ""
    
    '''''''''''''''''
'    txtBillingLocation = ""
'    lblBillLoc.Tag = ""
    txtNoEng = ""
    txtSitName = ""
    txtMacNo = ""
    txtSkill = ""
    txtAmcValue = ""
    lblModel2.Tag = ""
    
End Function

Private Function doAddFlexGrid()
Dim strTypeFlag As String
Dim strRenFlag As String
Dim iLoop As Integer
Dim introw As Integer
Dim intMax As Integer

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
intMax = introw + Val(txtQty) - 1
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
         
         .TextMatrix(iLoop, 10) = txtOrgLoc
         .TextMatrix(iLoop, 11) = txtSupLoc
         .TextMatrix(iLoop, 12) = txtAddress
         .TextMatrix(iLoop, 13) = strRenFlag
         .TextMatrix(iLoop, 14) = txtCustArea
         .TextMatrix(iLoop, 15) = txtCustDept
         .TextMatrix(iLoop, 16) = cboProgCat
         .TextMatrix(iLoop, 17) = lblCustArea.Tag
         .TextMatrix(iLoop, 18) = lblCustDept.Tag
         .TextMatrix(iLoop, 19) = ""  'Con SrNo
         
         ''''''''''''''''''''''''''''''''''''''''
         .TextMatrix(iLoop, 22) = txtBillingLocation        'BillLoc
         .TextMatrix(iLoop, 23) = lblBillLoc.Tag    'BillLoc Code
         .TextMatrix(iLoop, 24) = txtNoEng          'NoEng
         .TextMatrix(iLoop, 25) = txtSitName        'Site Name
         .TextMatrix(iLoop, 26) = txtSkill          'SkillSet
         .TextMatrix(iLoop, 27) = txtAmcValue       'AMC VALUE
         .TextMatrix(iLoop, 28) = lblModel1.Tag        '
         
                 
'         .Rows = .Rows + 1
         .Row = iLoop
         .Col = 2
'         Set msfEntryDtl.CellPicture = LoadPicture(App.Path & "\PIC\Help.bmp")
         Set msfEntryDtl.CellPicture = mdifrmCSMS.imlClaspAction.ListImages("HelpDtl").Picture
    End With
Next iLoop

End Function

Private Function doAssignDtls()
Dim iLoop As Integer

    With msfEntryDtl
         iLoop = .Row
         If Trim(.TextMatrix(iLoop, 4)) <> "" Then cboAmcType = .TextMatrix(iLoop, 4)
         If Trim(.TextMatrix(iLoop, 16)) <> "" Then cboProdDtlCat = .TextMatrix(iLoop, 16)
         
         txtprdtyp = .TextMatrix(iLoop, 5)
         txtPrdMak = .TextMatrix(iLoop, 6)
         txtPrdMdl = .TextMatrix(iLoop, 7)
         txtConfig = .TextMatrix(iLoop, 8)
         txtmcno = .TextMatrix(iLoop, 9)
         
'        txtorgArea = .TextMatrix(iLoop, 10)
         txtSupArea = .TextMatrix(iLoop, 11)
         txtCustAdd = .TextMatrix(iLoop, 12)
         txtCstArea = .TextMatrix(iLoop, 14)
         txtCstDept = .TextMatrix(iLoop, 15)
         lblCstArea.Tag = .TextMatrix(iLoop, 17)
         lblCstDept.Tag = .TextMatrix(iLoop, 18)
         
         '''''''''''''''''''''''''''''''''''''
         txtBillingArea = .TextMatrix(iLoop, 22)
         lblBillingArea.Tag = .TextMatrix(iLoop, 23)
         txtNoEngineers = .TextMatrix(iLoop, 24)
         txtSiteName = .TextMatrix(iLoop, 25)
'         txtmcno = .TextMatrix(iLoop, 26)
         txtSkillSet = .TextMatrix(iLoop, 26)
         txtAMCVal = .TextMatrix(iLoop, 27)
         lblModel2.Tag = .TextMatrix(iLoop, 28)
         
    End With
End Function

Private Function doModifyFlex()
Dim iLoop As Integer

    With msfEntryDtl
         iLoop = .Row
         .TextMatrix(iLoop, 4) = cboAmcType
         .TextMatrix(iLoop, 5) = txtprdtyp
         .TextMatrix(iLoop, 6) = txtPrdMak
         .TextMatrix(iLoop, 7) = txtPrdMdl
         .TextMatrix(iLoop, 8) = txtConfig
         .TextMatrix(iLoop, 9) = txtmcno
         
'        .TextMatrix(iLoop, 10) = txtorgArea
         .TextMatrix(iLoop, 11) = txtSupArea
         .TextMatrix(iLoop, 12) = txtCustAdd
         .TextMatrix(iLoop, 14) = txtCstArea
         .TextMatrix(iLoop, 15) = txtCstDept
         .TextMatrix(iLoop, 16) = cboProdDtlCat
         
         .TextMatrix(iLoop, 17) = lblCstArea.Tag
         .TextMatrix(iLoop, 18) = lblCstDept.Tag
         
         '''''''''''''''''''''''''''''''''''''''
         .TextMatrix(iLoop, 22) = txtBillingArea        'BillLoc
         .TextMatrix(iLoop, 23) = lblBillingArea.Tag    'BillLoc Code
         .TextMatrix(iLoop, 24) = txtNoEngineers        'NoEng
         .TextMatrix(iLoop, 25) = txtSiteName           'Site Name
         .TextMatrix(iLoop, 26) = txtSkillSet           'SkillSet
         .TextMatrix(iLoop, 27) = txtAMCVal             'AMC Value
         .TextMatrix(iLoop, 28) = lblModel2.Tag
         
         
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
    
    If getformValidate(Me, txtSuppArea, txtSunBillArea, txtCustrAdd, cboAMCTyp) = False Then Exit Sub
    'txtCustDept,
    If Trim(txtProdCat) <> "" Then
       If getformValidate(Me, txtPrdtType, txtPrdtMake, txtPrdtModel) = False Then Exit Sub
    End If
    
    For iLoop = 0 To txtSunMonths.count - 1
        If Val(txtSunMonths(iLoop)) = 0 Then
           Call doMsgDisplay("ASSL2025", "No Of Months")
           If txtSunMonths(iLoop).Enabled = True Then txtSunMonths(iLoop).SetFocus
           Exit Sub
        ElseIf Trim(txtServType(iLoop)) = "" Then
           Call doMsgDisplay("ASSL2025", "Service Type")
           If txtServType(iLoop).Enabled = True Then txtServType(iLoop).SetFocus
           Exit Sub
        Else
           intMonth = intMonth + Val(txtSunMonths(iLoop))
        End If
    Next iLoop
    If intMonth < Val(txtNoOfMonths) Then
       Call doMsgDisplay("ASSL9999", "Total Warranty Period Should Be Equal To " & Val(txtNoOfMonths))
       If txtSunMonths(txtSunSrNo.count - 1).Enabled = True Then txtSunMonths(txtSunSrNo.count - 1).SetFocus
       Exit Sub
    End If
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
         iLoop = .Row
         .TextMatrix(iLoop, 4) = cboAMCTyp
         .TextMatrix(iLoop, 5) = txtPrdtType
         .TextMatrix(iLoop, 6) = txtPrdtMake
         .TextMatrix(iLoop, 7) = txtPrdtModel
         .TextMatrix(iLoop, 8) = txtPrdtConfig
         .TextMatrix(iLoop, 9) = txtMachineNo
         
'        .TextMatrix(iLoop, 10) = txtOrginArea
         .TextMatrix(iLoop, 11) = txtSuppArea
         .TextMatrix(iLoop, 12) = txtCustrAdd
         .TextMatrix(iLoop, 14) = txtCustrArea
         .TextMatrix(iLoop, 15) = txtCustrDept
'        .TextMatrix(iLoop, 16) = cboProdDtlCat

         .TextMatrix(iLoop, 17) = lblCustrArea.Tag
         .TextMatrix(iLoop, 18) = lblCustrDept.Tag
         
         .TextMatrix(iLoop, 21) = txtHostId
         
         .TextMatrix(iLoop, 22) = txtSunBillArea        'BillLoc
         .TextMatrix(iLoop, 23) = lblSunBillArea.Tag    'BillLoc Code
         .TextMatrix(iLoop, 27) = txtAMC
         .TextMatrix(iLoop, 28) = lblprdmodel.Tag
         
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
    
    dtpAmcStartDate = glblServerDate
    dtpAmcStartDate.CustomFormat = "dd-MMM-yy"
    dtpAmcDate.CustomFormat = "dd-MMM-yy"
    dtpAmcEndDate.CustomFormat = "dd-MMM-yy"
    dtpPODate.CustomFormat = "dd-MMM-yy"
    dtpPODate = glblServerDate
        
End Sub

Private Sub doGridSunDtl()
Dim iLoop As Integer
With msfSundtls
     .Clear
     .BackColor = udtscreenInfo.lvwBackColor
     .GridLinesFixed = flexGridFlat
     .Font = glblFontName
     .Rows = 1
     .Row = 0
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
    Call doUserListadd(cboProgCat, "Machine", "Peripheral", "Software", "Network")
    Call doUserListadd(cboProdDtlCat, "Machine", "Peripheral", "Software", "Network")
    Call doUserListadd(cboAmcType, "AMC", "ASC", "FMS", "ONE TIME")
    Call doUserListadd(cboAmc, "AMC", "ASC", "FMS", "ONE TIME")
    Call doUserListadd(cboAMCTyp, "AMC", "ASC", "FMS", "ONE TIME")
    Call doUserListadd(cboType, "Old Data Available", "Old Data Not Available")
    Call doUserListadd(cboOLSR, "Yes", "No")
    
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
     .Row = 0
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
     .Text = "Area Vode"
     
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
     .Row = 0
     .RowHeight(0) = 400
     .Cols = 29
     
     For iLoop = 0 To 28
         .Col = iLoop
         .CellBackColor = RGB(255, 255, 200)
         .CellForeColor = RGB(132, 0, 0)
         .CellFontBold = True
         .CellAlignment = flexAlignCenterCenter
     Next
     .Col = 0
     .ColWidth(0) = 0
     .Text = "S.No."
     
     .Col = 1
     .ColWidth(1) = 0
     .Text = "Config No."
     
     .Col = 2
     .ColWidth(2) = 285
     .Text = ""
      
         
     .Col = 3
     .ColWidth(3) = 700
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
     .Text = "Supporting Area"
      
     .Col = 12
     .ColWidth(12) = 0
     .Text = "Customer Address"
            
     .Col = 13
     .ColWidth(13) = 0
     .Text = "Renewal Flag"
       
     .Col = 14
     .ColWidth(14) = 1800
     .Text = "Customer Area"
 
     .Col = 15
     .ColWidth(15) = 1200
     .Text = "Cust. Dept"
     
     .Col = 16
     .ColWidth(16) = 0
     .Text = "M/C Category"
     
     .Col = 17
     .ColWidth(17) = 0
     .Text = "CustAreaCode"

     .Col = 18
     .ColWidth(18) = 0
     .Text = "CustDepCode"
     
     .Col = 19
     .ColWidth(19) = 0
     .Text = "ConRecId"
     
     .Col = 20
     .ColWidth(20) = 0
     .Text = "ConSrNo"

     .Col = 21
     .ColWidth(21) = 0
     .Text = "Host Id"
     
     ''''''''''''''''''
     .Col = 22
     .ColWidth(22) = 0
     .Text = "BillLoc"
     
     .Col = 23
     .ColWidth(23) = 0
     .Text = "BillLocCode"
     
     .Col = 24
     .ColWidth(24) = 0
     .Text = "NoEng"
     
     .Col = 25
     .ColWidth(25) = 0
     .Text = "Site Name"
     
'     .Col = 26
'     .ColWidth(26) = 0
'     .Text = "M/C No"
     
     .Col = 26
     .ColWidth(26) = 0
     .Text = "SkillSet"
     
     .Col = 27
     .ColWidth(27) = 1500
     .Text = "AMC VALUE"
     
     .Col = 28
     .ColWidth(28) = 0
     .Text = "ModelRecId"
     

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
    If Trim(txtsearch) <> "" Then strsql = strsql & " AND  T_CustName like '" & Trim(txtsearch) & "%' "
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

Private Sub imgHelpBillingLoc_Click()
    Call doSelBillingLocation(True)
End Sub

Private Function doSelBillingLocation(blnFlag As Boolean)
Dim strsql As String
    strsql = " Select T_AName,T_sourceid FROM tbl_Area Order By T_AName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Location List", Replace(Trim(txtBillingLocation), "'", "''"), blnFlag)
    txtBillingLocation.Text = strSelName
    lblBillLoc.Tag = strSelCode
   
End Function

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
                " Tbl_Amc_Header as a,Tbl_Amc_Detail as b  Where  a.n_recordid =b.n_recordid And " & _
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
    Call doSelArea(True, txtCstArea)
End Sub

Private Sub imgHelpCstDept_Click()
    Call doSelDept(True, txtCstDept)
End Sub

Private Sub imgHelpCustArea_Click()
    Call doSelArea(True, txtCustArea)
End Sub

Private Function doSelArea(blnFlag As Boolean, txtName As Control)
Dim strsql As String
    strsql = " Select T_AreaName,T_AreaCode FROM tbl_CustArea Order By T_AreaName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Area List", Replace(Trim(txtName), "'", "''"), blnFlag)
    txtName.Text = strSelName
    If txtName.Name = "txtCustArea" Then lblCustArea.Tag = strSelCode
'       txtAddress = strSelName
'    End If
    If txtName.Name = "txtCstArea" Then lblCstArea.Tag = strSelCode
    If txtName.Name = "txtCustrArea" Then lblCustrArea.Tag = strSelCode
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
    Call doSelArea(True, txtCustrArea)
End Sub

Private Sub imgHelpCustrDept_Click()
    Call doSelDept(True, txtCustrDept)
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
      
    strsql = strsql & "  Order By T_MType "
      
    Call frmLstVew.dolvwcommonadd(strsql, "M/C Type List", Replace(Trim(txtprdtyp), "'", "''"), blnFlag)
    txtprdtyp = strSelName
    txtprdtyp.Tag = strSelCode
    
    txtPrdModel = ""
    lblModel2.Tag = ""
    
End Function

Private Sub imgHelpLoc_Click(Index As Integer)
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

Private Sub imgHelpManage_Click()
    Call doSelCustomer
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
    strsql = " Select T_AName,T_sourceid FROM tbl_Area Order By T_AName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Location List", Replace(Trim(txtName), "'", "''"), blnFlag)
    txtName.Text = strSelName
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
    
    strsql = " Select t_machinemodelname,N_recordid FROM Tbl_machine_model Where " & _
             " t_mtype ='" & Trim(txtPrdType) & "' And t_vendorname ='" & Trim(txtPrdMake) & "' " & _
             " Order By t_machinemodelname "
      
      
      
    Call frmLstVew.dolvwcommonadd(strsql, "Model List", Replace(Trim(txtPrdModel), "'", "''"), blnFlag)
    txtPrdModel = strSelName
    lblModel1.Tag = strSelCode
    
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
    
    strsql = " Select t_machinemodelname,N_recordid FROM Tbl_machine_model Where " & _
             " t_mtype ='" & Trim(txtprdtyp) & "' And t_vendorname ='" & Trim(txtPrdMak) & "' " & _
             " Order By t_machinemodelname "
            
    Call frmLstVew.dolvwcommonadd(strsql, "Department List", Replace(Trim(txtPrdMdl), "'", "''"), blnFlag)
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
    
    strsql = " Select t_machinemodelname,N_recordid FROM Tbl_machine_model Where " & _
             " t_mtype ='" & Trim(txtPrdtType) & "' And t_vendorname ='" & Trim(txtPrdtMake) & "' " & _
             " Order By t_machinemodelname "
            
    Call frmLstVew.dolvwcommonadd(strsql, "Model List", Replace(Trim(txtPrdtModel), "'", "''"), blnFlag)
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
    Call doSellocation(True, txtSupArea)
End Sub

Private Sub imgHelpSupLOc_Click()
    Call doSellocation(True, txtSupLoc)
End Sub

Private Sub imgHelpSuppArea_Click()
    Call doSellocation(True, txtSuppArea)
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
    
    If Trim(txtTodate(txtBillSNo.count - 1)) = "" Then
       Call doMsgDisplay("ASSL2025", "To Date")
       If txtTodate(txtBillSNo.count - 1).Enabled = True Then txtTodate(txtBillSNo.count - 1).SetFocus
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
    txtFrDate(txtBillSNo.count - 1) = DateAdd("d", 1, txtTodate(txtBillSNo.count - 2))
    txtFrDate(txtBillSNo.count - 1) = Format(txtFrDate(txtBillSNo.count - 1), glblDateFormat)
End Sub

Private Function doAddCtrls()
Dim intIndx As Integer
intIndx = txtBillSNo.count

VScrollBilling.Container = pctOuter
If VScrollBilling.Height + txtBillSNo(0).Height >= pctOuter.Height Then
   VScrollBilling.Height = pctOuter.Height
   VScrollBilling.Visible = True
Else
   VScrollBilling.Height = VScrollBilling.Height + txtBillSNo(0).Height
   VScrollBilling.Visible = True
End If

Load txtBillSNo(intIndx)
     txtBillSNo(intIndx).Top = txtBillSNo(intIndx - 1).Top + txtBillSNo(intIndx - 1).Height
     txtBillSNo(intIndx).Left = txtBillSNo(intIndx - 1).Left
     txtBillSNo(intIndx).Container = pctInner
     txtBillSNo(intIndx).TabIndex = txtBillSNo(intIndx - 1).TabIndex + 1
     txtBillSNo(intIndx).Tag = ""
     txtBillSNo(intIndx) = ""
     txtBillSNo(intIndx).Visible = True

Load txtFrDate(intIndx)
     txtFrDate(intIndx).Top = txtFrDate(intIndx - 1).Top + txtFrDate(intIndx - 1).Height
     txtFrDate(intIndx).Left = txtFrDate(intIndx - 1).Left
     txtFrDate(intIndx).Container = pctInner
     txtFrDate(intIndx) = ""
     txtFrDate(intIndx).TabIndex = txtBillSNo(intIndx).TabIndex + 1
     txtFrDate(intIndx).Visible = True

Load txtTodate(intIndx)
     txtTodate(intIndx).Top = txtTodate(intIndx - 1).Top + txtTodate(intIndx - 1).Height
     txtTodate(intIndx).Left = txtTodate(intIndx - 1).Left
     txtTodate(intIndx).Container = pctInner
     txtTodate(intIndx) = ""
     txtTodate(intIndx).TabIndex = txtFrDate(intIndx).TabIndex + 1
     txtTodate(intIndx).Visible = True
     
Load txtAmount(intIndx)
     txtAmount(intIndx).Top = txtAmount(intIndx - 1).Top + txtAmount(intIndx - 1).Height
     txtAmount(intIndx).Left = txtAmount(intIndx - 1).Left
     txtAmount(intIndx).Container = pctInner
     txtAmount(intIndx) = ""
     txtAmount(intIndx).TabIndex = txtTodate(intIndx).TabIndex + 1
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
   VScrollBilling.Max = pctInner.Height - pctOuter.Height
End If
End Function


Private Sub lblDelete_Click(Index As Integer)
    If Mid(txtPayMode, 1, 2) = "PP" Then Call doDeleteCntrl(Index)
End Sub


Private Function doRemoveCntrl()
Dim iLoop As Integer

    txtBillSNo(0) = 1
    txtFrDate(0) = ""
    txtTodate(0) = ""
    txtAmount(0) = ""
    txtPayDate(0) = ""
    
    If txtBillSNo.count > 1 Then
       For iLoop = 1 To txtBillSNo.count - 1
           Unload txtBillSNo(iLoop)
           Unload txtFrDate(iLoop)
           Unload txtTodate(iLoop)
           Unload txtAmount(iLoop)
           Unload txtPayDate(iLoop)
           Unload lblAdd(iLoop)
           Unload lblDelete(iLoop)
       Next iLoop
    End If
    pctInner.Height = txtBillSNo(0).Height
    VScrollBilling.Height = txtBillSNo(0).Height
    pctInner.Top = 0


End Function

Private Function doDeleteCntrl(Index As Integer)
Dim iLoop As Integer
    
    txtBillSNo(Index) = ""
    txtFrDate(Index) = ""
    txtTodate(Index) = ""
    txtAmount(Index) = ""
    txtPayDate(Index) = ""
    
    txtBillSNo(0) = 1
    If txtBillSNo.count > 1 Then
       For iLoop = Index To txtBillSNo.count - 2
           txtBillSNo(iLoop) = iLoop + 1
           txtFrDate(iLoop) = txtFrDate(iLoop + 1)
           txtTodate(iLoop) = txtTodate(iLoop + 1)
           txtAmount(iLoop) = txtAmount(iLoop + 1)
           txtPayDate(iLoop) = txtPayDate(iLoop + 1)
       Next iLoop
       pctInner.Height = pctInner.Height - txtBillSNo(0).Height
       If pctInner.Height < pctOuter.Height Then
          VScrollBilling.Height = VScrollBilling.Height - txtBillSNo(0).Height
       End If
       
       On Error Resume Next
       iLoop = txtBillSNo.count - 1
       Unload txtBillSNo(iLoop)
       Unload txtFrDate(iLoop)
       Unload txtTodate(iLoop)
       Unload txtAmount(iLoop)
       Unload txtPayDate(iLoop)
       Unload lblAdd(iLoop)
       Unload lblDelete(iLoop)
    Else
       VScrollBilling.Height = txtBillSNo(0).Height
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
    introw = msfDisplayDtl.Row
    
    If msfDisplayDtl.Col = 0 And msfDisplayDtl.Row > 0 Then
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
iLoop = msfDisplayDtl.Row
   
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
                 
         .Row = .Rows - 1
         .Col = 2
'         Set msfEntryDtl.CellPicture = LoadPicture(App.Path & "\PIC\Help.bmp")
         Set msfEntryDtl.CellPicture = mdifrmCSMS.imlClaspAction.ListImages("HelpDtl").Picture
         
    End With
End Function

Private Sub msfEntryDtl_DblClick()
    If msfEntryDtl.Col = 2 And msfEntryDtl.Row > 0 Then
       Call doLockfrm(Me)
       If UCase(msfEntryDtl.TextMatrix(msfEntryDtl.Row, 6)) = "SUN" Then
            Call doAssignSunDtls
            fraSun.Visible = True
            fraSun.Enabled = True
       Else
            Call doAssignDtls
            fraModify.Visible = True
            fraModify.Enabled = True
       End If
    End If
    If msfEntryDtl.Col = 3 And msfEntryDtl.Row > 0 Then
       If MsgBox("Do U Want To Delete The Record", vbQuestion + vbYesNo) = vbYes Then
          Call doDelSunFlex(msfEntryDtl.TextMatrix(msfEntryDtl.Row, 0))
          Call doDeleteFlexCol(msfEntryDtl.Row)
       End If
    End If
End Sub



Private Function doAssignSunDtls()
Dim iLoop As Integer

    With msfEntryDtl
         iLoop = .Row
         If Trim(.TextMatrix(iLoop, 4)) <> "" Then cboAMCTyp = .TextMatrix(iLoop, 4)
         txtProdCat = .TextMatrix(iLoop, 16)
         
         txtProdCat.Tag = .TextMatrix(iLoop, 0)
         
         txtPrdtType = .TextMatrix(iLoop, 5)
         txtPrdtMake = .TextMatrix(iLoop, 6)
         txtPrdtModel = .TextMatrix(iLoop, 7)
         txtPrdtConfig = .TextMatrix(iLoop, 8)
         txtMachineNo = .TextMatrix(iLoop, 9)
         
'         txtOrginArea = .TextMatrix(iLoop, 10)
         txtSuppArea = .TextMatrix(iLoop, 11)
         txtCustrAdd = .TextMatrix(iLoop, 12)
         txtCustrArea = .TextMatrix(iLoop, 14)
         txtCustrDept = .TextMatrix(iLoop, 15)
         txtHostId = .TextMatrix(iLoop, 21)
         
         txtSunBillArea = .TextMatrix(iLoop, 22)
         lblSunBillArea.Tag = .TextMatrix(iLoop, 23)
         
         lblprdmodel.Tag = msfEntryDtl.TextMatrix(iLoop, 28)
         txtAMC = .TextMatrix(iLoop, 27)
         lblCustrArea.Tag = .TextMatrix(iLoop, 17)
         lblCustrDept.Tag = .TextMatrix(iLoop, 18)
         txtSunSrNo(0) = 1
         txtCntStDtlDate(0) = Format(dtpAmcStartDate, glblDateFormat)
         
    End With
    
    If msfSundtls.Rows > 1 Then
       With msfEntryDtl
            For iLoop = 1 To msfSundtls.Rows - 1
                If msfEntryDtl.TextMatrix(.Row, 0) = msfSundtls.TextMatrix(iLoop, 1) Then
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

               Next iLoop
           End With
       End If
       msfEntryDtl.Rows = msfEntryDtl.Rows - 1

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
                " Tbl_Amc_Header as a,Tbl_Amc_Detail as b  Where  a.n_recordid =b.n_recordid And " & _
                " a.T_CustCode ='" & lblCustName.Tag & "' And a.T_AreaCode ='" & lblArea.Tag & "' " & _
                " And a.T_DeptCode ='" & lblDept.Tag & "' And b.T_conflag='N'"
       If strMode = "MODIFY" Then strsql = strsql & " AND  a.T_AMCContractNumber  <> '" & Trim(txtAmcContractNumber) & "'"
     
       Call doSqlSelect(strsql, adrsDate)
       Call doDataListAdd(adrsDate, cboDate, "D_AMCContractDate")
   End If

Set adrsDate = Nothing
End Function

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

Private Sub txtBillingLocation_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtBillingLocation_Validate(Cancel As Boolean)
    If Trim(txtBillingLocation) <> "" Then Call doSelBillingLocation(False)
End Sub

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
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCstArea_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 Then lblCstArea.Tag = ""
End Sub

Private Sub txtCstArea_Validate(Cancel As Boolean)
    If Trim(txtCstArea) <> "" Then Call doSelArea(False, txtCstArea)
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
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustrArea_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 Then lblCustrArea.Tag = ""
End Sub

Private Sub txtCustrArea_Validate(Cancel As Boolean)
    If Trim(txtCustrArea) <> "" Then Call doSelArea(False, txtCustrArea)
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
    Call doMonthNumControl(KeyAscii, txtNoEng)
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
          txtTodate(iLoop) = Format(dtToDate, glblDateFormat)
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
    txtTodate(Index).Locked = blnFlag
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
       If doDateValidate(txtPayDate(Index), txtTodate(Index)) Then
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
    Call doMonthNumControl(KeyAscii, txtQty)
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

Private Sub txtSiteName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSitName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub


Private Sub txtSkill_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSkillSet_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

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
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSupArea_Validate(Cancel As Boolean)
    If Trim(txtSupArea) <> "" Then Call doSellocation(False, txtSupArea)
End Sub

Private Sub txtSupLoc_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSupLoc_Validate(Cancel As Boolean)
    If Trim(txtSupLoc) <> "" Then Call doSellocation(False, txtSupLoc)
End Sub

Private Sub VsScroll()
If VScrollBilling.Visible Then
   VScrollBilling.SmallChange = txtBillSNo(0).Height
   If pctInner.Height > pctOuter.Height Then
      pctInner.Top = -VScrollBilling.Value
   End If
End If
End Sub

Private Sub txtSuppArea_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSuppArea_Validate(Cancel As Boolean)
    If Trim(txtSuppArea) <> "" Then Call doSellocation(False, txtSuppArea)
End Sub

Private Sub txtTodate_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtToDate_LostFocus(Index As Integer)
    If Trim(txtTodate(Index)) <> "" Then
       If IsDate(Trim(txtTodate(Index))) = False Then
          Call doMsgDisplay("ASSL4004")
          If txtTodate(Index).Enabled = True Then txtTodate(Index).SetFocus
          Exit Sub
       End If
       If doDateValidate(txtTodate(Index), dtpAmcEndDate) Then
          Call doMsgDisplay("ASSL2021", "To Date ", " Expiry Date")
          If txtTodate(Index).Enabled = True Then txtTodate(Index).SetFocus
          Exit Sub
       End If
        
       If doDateValidate(txtFrDate(Index), txtTodate(Index)) Then
          Call doMsgDisplay("ASSL2021", "To Date ", " From Date")
          If txtTodate(Index).Enabled = True Then txtTodate(Index).SetFocus
          Exit Sub
       End If
       txtTodate(Index) = Format(txtTodate(Index), glblDateFormat)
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
   If Trim(txtCustomer(0)) = "" And Trim(txtCustomer(1)) = "" And Trim(txtCustomer(2)) = "" And Trim(txtCustomer(3)) = "" Then
      txtCustomer(0).SetFocus
      Exit Sub
   End If
End If

    strsql = " Select a.T_AMCContractNumber,a.D_AMCContractDate,a.T_CustCode,a.T_AreaCode, " & _
            " a.N_AMCContractValue,a.N_BillType,b.T_CustName,c.T_DeptName,d.T_AreaName  " & _
            " FROM Tbl_Amc_Header as a, tbl_CustName as b, tbl_CustDept as c,tbl_CustArea as d  " & _
            " WHERE  a.T_CustCode = b.T_CustCode  AND a.T_DeptCode = c.T_DeptCode  AND  " & _
            " a.T_AreaCode = d.T_AreaCode  "
  
    If Trim(txtCustomer(0)) <> "" And Trim(txtCustomer(0)) <> "0" Then
       strsql = strsql & " And b.T_CustName like '" & Trim(txtCustomer(0)) & "%' "
    End If
    
    If Trim(txtCustomer(1)) <> "" Then
       strsql = strsql & " And a.D_AMCContractDate = " & glblDateConnect & Format(txtCustomer(1), glblDateFormat) & glblDateConnect & ""
    End If
         
    If Trim(txtCustomer(2)) <> "" Then
       strsql = strsql & " And a.T_AMCContractNumber like '" & Trim(txtCustomer(2)) & "%' "
    End If
    
    If Trim(txtCustomer(3)) <> "" Then
       strsql = strsql & " And d.T_AreaName like '" & Trim(txtCustomer(3)) & "%' "
    End If

    If strCon <> "" Then strsql = strsql & " And a.D_AMCContractDate = " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & ""

strsql = strsql & " Order By b.T_CustName"

Call doSqlSelect(strsql, adrsCustomer)

lvwAmc.ListItems.Clear
If adrsCustomer.RecordCount > 0 Then
   adrsCustomer.MoveFirst
   Do Until adrsCustomer.EOF
      With lvwAmc
           Set lstItem = .ListItems.Add(, , adrsCustomer.AbsolutePosition)
           If Not IsNull(adrsCustomer("T_CustName")) Then lstItem.SubItems(1) = adrsCustomer("T_CustName")
           If Not IsNull(adrsCustomer("T_AreaName")) Then lstItem.SubItems(2) = adrsCustomer("T_AreaName")
           If Not IsNull(adrsCustomer("D_AMCContractDate")) Then lstItem.SubItems(3) = Format(adrsCustomer("D_AMCContractDate"), glblDateFormat)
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

