VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmMappedAMC 
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   7320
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
   ScaleHeight     =   7320
   ScaleWidth      =   11970
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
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
      TabIndex        =   0
      Top             =   0
      Visible         =   0   'False
      Width           =   12255
      Begin VB.CommandButton cmdCancel 
         Appearance      =   0  'Flat
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   300
         Left            =   10680
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   6780
         Width           =   1000
      End
      Begin VB.CommandButton cmdOk 
         Caption         =   "Ok"
         Height          =   300
         Left            =   9480
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   6780
         Width           =   1125
      End
      Begin TabDlg.SSTab SSTAmc 
         Height          =   6255
         Left            =   240
         TabIndex        =   3
         Top             =   360
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   11033
         _Version        =   393216
         Tabs            =   4
         TabsPerRow      =   4
         TabHeight       =   520
         TabCaption(0)   =   "Contract Details"
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "lblReq(14)"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "lblReq(13)"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "lblReq(12)"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "lblReq(11)"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "Shape16"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "Label49"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "Label26"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "Label10"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "Label8"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "Label38"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "Label25"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "Label2"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "Label1"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).Control(13)=   "lblArea"
         Tab(0).Control(13).Enabled=   0   'False
         Tab(0).Control(14)=   "lblDept"
         Tab(0).Control(14).Enabled=   0   'False
         Tab(0).Control(15)=   "Shape2"
         Tab(0).Control(15).Enabled=   0   'False
         Tab(0).Control(16)=   "lblCustName"
         Tab(0).Control(16).Enabled=   0   'False
         Tab(0).Control(17)=   "Label17"
         Tab(0).Control(17).Enabled=   0   'False
         Tab(0).Control(18)=   "Label15"
         Tab(0).Control(18).Enabled=   0   'False
         Tab(0).Control(19)=   "Label42"
         Tab(0).Control(19).Enabled=   0   'False
         Tab(0).Control(20)=   "Label5"
         Tab(0).Control(20).Enabled=   0   'False
         Tab(0).Control(21)=   "Label43"
         Tab(0).Control(21).Enabled=   0   'False
         Tab(0).Control(22)=   "Label4"
         Tab(0).Control(22).Enabled=   0   'False
         Tab(0).Control(23)=   "Label3"
         Tab(0).Control(23).Enabled=   0   'False
         Tab(0).Control(24)=   "Label21"
         Tab(0).Control(24).Enabled=   0   'False
         Tab(0).Control(25)=   "Label9"
         Tab(0).Control(25).Enabled=   0   'False
         Tab(0).Control(26)=   "Label7"
         Tab(0).Control(26).Enabled=   0   'False
         Tab(0).Control(27)=   "imgHelpManage"
         Tab(0).Control(27).Enabled=   0   'False
         Tab(0).Control(28)=   "Label11"
         Tab(0).Control(28).Enabled=   0   'False
         Tab(0).Control(29)=   "Label18"
         Tab(0).Control(29).Enabled=   0   'False
         Tab(0).Control(30)=   "Label20"
         Tab(0).Control(30).Enabled=   0   'False
         Tab(0).Control(31)=   "dtpPODate"
         Tab(0).Control(31).Enabled=   0   'False
         Tab(0).Control(32)=   "dtpAmcEndDate"
         Tab(0).Control(32).Enabled=   0   'False
         Tab(0).Control(33)=   "dtpAmcDate"
         Tab(0).Control(33).Enabled=   0   'False
         Tab(0).Control(34)=   "lstCommon"
         Tab(0).Control(34).Enabled=   0   'False
         Tab(0).Control(35)=   "pctLocOuter"
         Tab(0).Control(35).Enabled=   0   'False
         Tab(0).Control(36)=   "txtBillValue"
         Tab(0).Control(36).Enabled=   0   'False
         Tab(0).Control(37)=   "cboResolution"
         Tab(0).Control(37).Enabled=   0   'False
         Tab(0).Control(38)=   "cboResponse"
         Tab(0).Control(38).Enabled=   0   'False
         Tab(0).Control(39)=   "txtPayMode"
         Tab(0).Control(39).Enabled=   0   'False
         Tab(0).Control(40)=   "txtSearch"
         Tab(0).Control(40).Enabled=   0   'False
         Tab(0).Control(41)=   "cboPmFrequency"
         Tab(0).Control(41).Enabled=   0   'False
         Tab(0).Control(42)=   "txtSlaRemarks"
         Tab(0).Control(42).Enabled=   0   'False
         Tab(0).Control(43)=   "cboSlaType"
         Tab(0).Control(43).Enabled=   0   'False
         Tab(0).Control(44)=   "txtArea"
         Tab(0).Control(44).Enabled=   0   'False
         Tab(0).Control(45)=   "txtDept"
         Tab(0).Control(45).Enabled=   0   'False
         Tab(0).Control(46)=   "cmdInsert"
         Tab(0).Control(46).Enabled=   0   'False
         Tab(0).Control(47)=   "txtCustomerName"
         Tab(0).Control(47).Enabled=   0   'False
         Tab(0).Control(48)=   "txtPOReference"
         Tab(0).Control(48).Enabled=   0   'False
         Tab(0).Control(49)=   "txtNoOfMonths"
         Tab(0).Control(49).Enabled=   0   'False
         Tab(0).Control(50)=   "txtAmcContractNumber"
         Tab(0).Control(50).Enabled=   0   'False
         Tab(0).Control(51)=   "txtContractValue"
         Tab(0).Control(51).Enabled=   0   'False
         Tab(0).Control(52)=   "txtSpecialCommitment"
         Tab(0).Control(52).Enabled=   0   'False
         Tab(0).Control(53)=   "txtHoCustomerName"
         Tab(0).Control(53).Enabled=   0   'False
         Tab(0).Control(54)=   "txtHoDept"
         Tab(0).Control(54).Enabled=   0   'False
         Tab(0).Control(55)=   "txtHoArea"
         Tab(0).Control(55).Enabled=   0   'False
         Tab(0).Control(56)=   "txtOlsr"
         Tab(0).Control(56).Enabled=   0   'False
         Tab(0).Control(57)=   "txtAmcStartDate"
         Tab(0).Control(57).Enabled=   0   'False
         Tab(0).ControlCount=   58
         TabCaption(1)   =   "Machine Details"
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Shape3"
         Tab(1).Control(1)=   "fraEntryDtl"
         Tab(1).Control(2)=   "fraCtlDtl"
         Tab(1).ControlCount=   3
         TabCaption(2)   =   "Bill Details"
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "lblReq(1)"
         Tab(2).Control(1)=   "Shape10"
         Tab(2).Control(2)=   "lblReq(4)"
         Tab(2).Control(3)=   "lblReq(6)"
         Tab(2).Control(4)=   "lblReq(8)"
         Tab(2).Control(5)=   "lblReq(10)"
         Tab(2).Control(6)=   "pctOuter"
         Tab(2).ControlCount=   7
         TabCaption(3)   =   "Spectrum Details"
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "Shape15"
         Tab(3).Control(1)=   "msfSundtls"
         Tab(3).ControlCount=   2
         Begin VB.TextBox txtAmcStartDate 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1560
            MaxLength       =   10
            TabIndex        =   123
            ToolTipText     =   "Enter Total Contract Value"
            Top             =   2760
            Width           =   1095
         End
         Begin VB.TextBox txtOlsr 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1560
            MaxLength       =   25
            TabIndex        =   122
            Tag             =   "OLSR"
            Top             =   2400
            Width           =   2295
         End
         Begin VB.TextBox txtHoArea 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   8040
            Locked          =   -1  'True
            TabIndex        =   118
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   1200
            Width           =   3240
         End
         Begin VB.TextBox txtHoDept 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   8040
            Locked          =   -1  'True
            TabIndex        =   117
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   900
            Width           =   3240
         End
         Begin VB.TextBox txtHoCustomerName 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   8040
            Locked          =   -1  'True
            TabIndex        =   116
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   600
            Width           =   3240
         End
         Begin VB.Frame fraCtlDtl 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   2175
            Left            =   -74760
            TabIndex        =   45
            Top             =   600
            Width           =   11055
            Begin VB.CommandButton cmdsubmit 
               Caption         =   "Ok"
               Height          =   255
               Left            =   9960
               Style           =   1  'Graphical
               TabIndex        =   58
               Top             =   1730
               Width           =   975
            End
            Begin VB.TextBox txtQty 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               ForeColor       =   &H00FF0000&
               Height          =   285
               Left            =   10320
               MaxLength       =   4
               TabIndex        =   57
               Tag             =   "Quantity"
               Top             =   800
               Width           =   615
            End
            Begin VB.TextBox txtAddress 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   2040
               MaxLength       =   200
               TabIndex        =   56
               Tag             =   "Customer Address"
               Top             =   800
               Width           =   3255
            End
            Begin VB.TextBox txtOrgLoc 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   285
               Left            =   2040
               MaxLength       =   50
               TabIndex        =   55
               Tag             =   "Originating Location"
               ToolTipText     =   "Maximum Length 50"
               Top             =   200
               Width           =   3240
            End
            Begin VB.TextBox txtSupLoc 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   285
               Left            =   7680
               MaxLength       =   50
               TabIndex        =   54
               Tag             =   "Supporting Location"
               ToolTipText     =   "Maximum Length 50"
               Top             =   200
               Width           =   3240
            End
            Begin VB.TextBox txtCustArea 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   2040
               MaxLength       =   50
               TabIndex        =   53
               Tag             =   "Customer Area"
               ToolTipText     =   "Maximum Length 50"
               Top             =   500
               Width           =   3000
            End
            Begin VB.TextBox txtCustDept 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   7680
               MaxLength       =   50
               TabIndex        =   52
               Tag             =   "Customer Department"
               ToolTipText     =   "Maximum Length 50"
               Top             =   500
               Width           =   3000
            End
            Begin VB.TextBox txtPrdType 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   285
               Left            =   7680
               MaxLength       =   50
               TabIndex        =   51
               Tag             =   "Product Type"
               ToolTipText     =   "Maximum Length 50"
               Top             =   1100
               Width           =   3240
            End
            Begin VB.TextBox txtPrdMake 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   285
               Left            =   2040
               TabIndex        =   50
               Tag             =   "Customer Name"
               ToolTipText     =   "Maximum Length 50"
               Top             =   1400
               Width           =   3240
            End
            Begin VB.TextBox txtPrdModel 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   285
               Left            =   7680
               TabIndex        =   49
               Tag             =   "Product Model"
               ToolTipText     =   "Maximum Length 50"
               Top             =   1400
               Width           =   3240
            End
            Begin VB.ComboBox cboProdCat 
               Enabled         =   0   'False
               Height          =   315
               Left            =   2040
               Style           =   2  'Dropdown List
               TabIndex        =   48
               Tag             =   "ProduCt Category"
               Top             =   1085
               Width           =   3255
            End
            Begin VB.TextBox txtConfiguration 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   2040
               MaxLength       =   50
               TabIndex        =   47
               Top             =   1715
               Width           =   3240
            End
            Begin VB.ComboBox cboAmc 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               ForeColor       =   &H00000000&
               Height          =   315
               Left            =   7680
               Style           =   2  'Dropdown List
               TabIndex        =   46
               Tag             =   "AMC Type"
               Top             =   785
               Width           =   1335
            End
            Begin VB.Label Label14 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Product Category"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   120
               TabIndex        =   70
               Top             =   1145
               Width           =   1620
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Product Model"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   5760
               TabIndex        =   69
               Top             =   1445
               Width           =   1200
            End
            Begin VB.Label Label13 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Product Type"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   5760
               TabIndex        =   68
               Top             =   1145
               Width           =   1125
            End
            Begin VB.Label Label16 
               BackStyle       =   0  'Transparent
               Caption         =   "Product Make"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   120
               TabIndex        =   67
               Top             =   1415
               Width           =   1335
            End
            Begin VB.Label lblCustArea 
               BackStyle       =   0  'Transparent
               Caption         =   "Customer Area"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   120
               TabIndex        =   66
               Top             =   515
               Width           =   1575
            End
            Begin VB.Label Label19 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Quantity"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   9360
               TabIndex        =   65
               Top             =   845
               Width           =   840
            End
            Begin VB.Label lblSupLoc 
               BackStyle       =   0  'Transparent
               Caption         =   "Supporting Location"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   5760
               TabIndex        =   64
               Top             =   210
               Width           =   1695
            End
            Begin VB.Label lblOrgLoc 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Originating Location"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   120
               TabIndex        =   63
               Top             =   245
               Width           =   1695
            End
            Begin VB.Label Label23 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Customer Address"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   120
               TabIndex        =   62
               Top             =   845
               Width           =   1590
            End
            Begin VB.Shape Shape7 
               BorderColor     =   &H00008000&
               BorderWidth     =   2
               Height          =   2025
               Left            =   15
               Top             =   120
               Width           =   11000
            End
            Begin VB.Image imgHelpCustArea 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   5025
               Stretch         =   -1  'True
               Top             =   500
               Width           =   255
            End
            Begin VB.Image imgHelpCustDept 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   10665
               Stretch         =   -1  'True
               Top             =   495
               Width           =   255
            End
            Begin VB.Label lblCustDept 
               BackStyle       =   0  'Transparent
               Caption         =   "Customer Dept"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   5760
               TabIndex        =   61
               Top             =   510
               Width           =   1455
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Configuration"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   120
               TabIndex        =   60
               Top             =   1760
               Width           =   1155
            End
            Begin VB.Label Label39 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "AMC Type"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   5760
               TabIndex        =   59
               Top             =   845
               Width           =   870
            End
         End
         Begin VB.TextBox txtSpecialCommitment 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1560
            MaxLength       =   50
            TabIndex        =   42
            ToolTipText     =   "Enter Special Commitments"
            Top             =   3765
            Width           =   5055
         End
         Begin VB.TextBox txtContractValue 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   5160
            MaxLength       =   10
            TabIndex        =   41
            Tag             =   "Contract Value"
            Top             =   2100
            Width           =   1455
         End
         Begin VB.TextBox txtAmcContractNumber 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   1560
            Locked          =   -1  'True
            MaxLength       =   25
            TabIndex        =   40
            Top             =   1500
            Width           =   2295
         End
         Begin VB.TextBox txtNoOfMonths 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   3465
            MaxLength       =   2
            TabIndex        =   39
            Tag             =   "No Of Months"
            Top             =   2760
            Width           =   375
         End
         Begin VB.TextBox txtPOReference 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1560
            MaxLength       =   25
            TabIndex        =   38
            ToolTipText     =   "Enter Purchase Order Reference Number"
            Top             =   1800
            Width           =   2295
         End
         Begin VB.TextBox txtCustomerName 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1560
            Locked          =   -1  'True
            TabIndex        =   37
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   600
            Width           =   3360
         End
         Begin VB.CommandButton cmdInsert 
            Caption         =   "Insert"
            Height          =   285
            Left            =   5280
            Style           =   1  'Graphical
            TabIndex        =   35
            Top             =   585
            Width           =   960
         End
         Begin VB.TextBox txtDept 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1560
            Locked          =   -1  'True
            TabIndex        =   34
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   900
            Width           =   3600
         End
         Begin VB.TextBox txtArea 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1560
            Locked          =   -1  'True
            TabIndex        =   33
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   1200
            Width           =   3600
         End
         Begin VB.ComboBox cboSlaType 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   1560
            Style           =   2  'Dropdown List
            TabIndex        =   32
            ToolTipText     =   "Select Mode Of Payment"
            Top             =   3060
            Width           =   2295
         End
         Begin VB.TextBox txtSlaRemarks 
            Appearance      =   0  'Flat
            Height          =   525
            Left            =   1560
            MaxLength       =   250
            MultiLine       =   -1  'True
            TabIndex        =   31
            Top             =   4080
            Width           =   5055
         End
         Begin VB.Frame fraEntryDtl 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   3135
            Left            =   -74760
            TabIndex        =   29
            Top             =   2760
            Width           =   11055
            Begin MSFlexGridLib.MSFlexGrid msfEntryDtl 
               Height          =   2775
               Left            =   120
               TabIndex        =   30
               Top             =   240
               Width           =   10815
               _ExtentX        =   19076
               _ExtentY        =   4895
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
            Begin VB.Shape Shape9 
               BorderColor     =   &H00008000&
               BorderWidth     =   2
               Height          =   2985
               Left            =   15
               Top             =   120
               Width           =   10995
            End
         End
         Begin VB.PictureBox pctOuter 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   2700
            Left            =   -74160
            ScaleHeight     =   2670
            ScaleWidth      =   9675
            TabIndex        =   19
            Top             =   1680
            Width           =   9705
            Begin VB.VScrollBar VScrollBilling 
               Height          =   270
               Left            =   9360
               TabIndex        =   28
               Top             =   0
               Width           =   255
            End
            Begin VB.PictureBox pctInner 
               Appearance      =   0  'Flat
               BorderStyle     =   0  'None
               ForeColor       =   &H80000008&
               Height          =   270
               Left            =   -120
               ScaleHeight     =   270
               ScaleWidth      =   9495
               TabIndex        =   20
               Top             =   0
               Width           =   9495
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
                  TabIndex        =   25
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
                  Left            =   600
                  Locked          =   -1  'True
                  MaxLength       =   40
                  TabIndex        =   24
                  Tag             =   "Item Code"
                  Top             =   0
                  Width           =   1815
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
                  TabIndex        =   23
                  Tag             =   "Description"
                  ToolTipText     =   "Maximum Length 40"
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
                  TabIndex        =   22
                  Tag             =   "Quantity"
                  Top             =   0
                  Width           =   2175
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
                  Left            =   6720
                  Locked          =   -1  'True
                  MaxLength       =   40
                  TabIndex        =   21
                  Tag             =   "Quantity"
                  Top             =   0
                  Width           =   2175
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
                  TabIndex        =   27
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
                  Left            =   9195
                  TabIndex        =   26
                  ToolTipText     =   "Click Here To Remove The Item"
                  Top             =   30
                  Width           =   135
               End
            End
         End
         Begin VB.ComboBox cboPmFrequency 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   5160
            Style           =   2  'Dropdown List
            TabIndex        =   18
            ToolTipText     =   "Select Mode Of Payment"
            Top             =   3060
            Width           =   1455
         End
         Begin VB.TextBox txtSearch 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   8640
            MaxLength       =   50
            TabIndex        =   17
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   1500
            Width           =   2640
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
            Width           =   2295
         End
         Begin VB.ComboBox cboResponse 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   1560
            Style           =   2  'Dropdown List
            TabIndex        =   15
            ToolTipText     =   "Select Mode Of Payment"
            Top             =   3420
            Width           =   2295
         End
         Begin VB.ComboBox cboResolution 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   5160
            Style           =   2  'Dropdown List
            TabIndex        =   14
            ToolTipText     =   "Select Mode Of Payment"
            Top             =   3420
            Width           =   1455
         End
         Begin VB.TextBox txtBillValue 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   5160
            MaxLength       =   10
            TabIndex        =   13
            Tag             =   "Billing Amount"
            ToolTipText     =   "Enter Total Contract Value"
            Top             =   2400
            Width           =   1455
         End
         Begin VB.PictureBox pctLocOuter 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   870
            Left            =   360
            ScaleHeight     =   825.517
            ScaleMode       =   0  'User
            ScaleWidth      =   6075
            TabIndex        =   4
            Top             =   5040
            Width           =   6105
            Begin VB.PictureBox PctLocInner 
               Appearance      =   0  'Flat
               BorderStyle     =   0  'None
               ForeColor       =   &H80000008&
               Height          =   285
               Left            =   -120
               ScaleHeight     =   285
               ScaleWidth      =   5895
               TabIndex        =   6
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
                  Left            =   3480
                  MaxLength       =   40
                  TabIndex        =   10
                  Tag             =   "Description"
                  Top             =   0
                  Width           =   1935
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
                  TabIndex        =   9
                  Tag             =   "Item Code"
                  Top             =   0
                  Width           =   1395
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
                  TabIndex        =   8
                  TabStop         =   0   'False
                  Top             =   0
                  Width           =   1710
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
                  TabIndex        =   7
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
                  TabIndex        =   12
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
                  TabIndex        =   11
                  ToolTipText     =   "Click Here To Add An Item"
                  Top             =   0
                  Width           =   165
                  WordWrap        =   -1  'True
               End
            End
            Begin VB.VScrollBar VScrollLoc 
               Height          =   270
               Left            =   5800
               TabIndex        =   5
               Top             =   0
               Width           =   255
            End
         End
         Begin MSComctlLib.ListView lstCommon 
            Height          =   4215
            Left            =   6720
            TabIndex        =   36
            Top             =   1800
            Width           =   4575
            _ExtentX        =   8070
            _ExtentY        =   7435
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
         Begin MSComCtl2.DTPicker dtpAmcDate 
            Height          =   285
            Left            =   5160
            TabIndex        =   43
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
            Format          =   22806531
            CurrentDate     =   36928
         End
         Begin MSComCtl2.DTPicker dtpAmcEndDate 
            Height          =   285
            Left            =   5160
            TabIndex        =   44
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
            Format          =   22806531
            CurrentDate     =   36930
         End
         Begin MSFlexGridLib.MSFlexGrid msfSundtls 
            Height          =   4335
            Left            =   -74760
            TabIndex        =   71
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
            TabIndex        =   72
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
            Format          =   22806531
            CurrentDate     =   36928
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            Caption         =   "Area Name H.O."
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   6360
            TabIndex        =   121
            Top             =   1245
            Width           =   1395
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            Caption         =   "Dept. / Branch H.O."
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   6360
            TabIndex        =   120
            Top             =   945
            Width           =   1695
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Cust Name H.O."
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   6360
            TabIndex        =   119
            Top             =   645
            Width           =   1380
         End
         Begin VB.Image imgHelpManage 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   4920
            Stretch         =   -1  'True
            Top             =   600
            Width           =   255
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Remarks"
            Height          =   195
            Left            =   240
            TabIndex        =   102
            Top             =   3810
            Width           =   870
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Contract Value"
            Height          =   195
            Left            =   3880
            TabIndex        =   101
            Top             =   2145
            Width           =   1290
         End
         Begin VB.Label Label21 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Payment Mode"
            Height          =   195
            Left            =   240
            TabIndex        =   100
            Top             =   2145
            Width           =   1260
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Months"
            Height          =   195
            Left            =   2760
            TabIndex        =   99
            Top             =   2805
            Width           =   645
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "AMC St Date"
            Height          =   195
            Left            =   240
            TabIndex        =   98
            Top             =   2805
            Width           =   1095
         End
         Begin VB.Label Label43 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Expiry Date"
            Height          =   195
            Left            =   3885
            TabIndex        =   97
            Top             =   2805
            Width           =   1050
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "P.O. Reference"
            Height          =   195
            Left            =   240
            TabIndex        =   96
            Top             =   1845
            Width           =   1350
         End
         Begin VB.Label Label42 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "P.O. Date"
            Height          =   195
            Left            =   3880
            TabIndex        =   95
            Top             =   1845
            Width           =   825
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Contract No."
            Height          =   195
            Left            =   240
            TabIndex        =   94
            Top             =   1545
            Width           =   1080
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Contract Date"
            Height          =   195
            Left            =   3880
            TabIndex        =   93
            Top             =   1545
            Width           =   1230
         End
         Begin VB.Label lblCustName 
            AutoSize        =   -1  'True
            Caption         =   "Cust Name"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   240
            TabIndex        =   92
            Top             =   645
            Width           =   945
         End
         Begin VB.Shape Shape2 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   5625
            Left            =   120
            Top             =   480
            Width           =   11295
         End
         Begin VB.Label lblDept 
            AutoSize        =   -1  'True
            Caption         =   "Dept. / Branch"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   240
            TabIndex        =   91
            Top             =   945
            Width           =   1260
         End
         Begin VB.Label lblArea 
            AutoSize        =   -1  'True
            Caption         =   "Area Name"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   240
            TabIndex        =   90
            Top             =   1245
            Width           =   960
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "SLA Type"
            Height          =   195
            Left            =   240
            TabIndex        =   89
            Top             =   3120
            Width           =   810
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "SLA Remarks"
            Height          =   195
            Left            =   240
            TabIndex        =   88
            Top             =   4080
            Width           =   1155
         End
         Begin VB.Shape Shape3 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   5625
            Left            =   -74880
            Top             =   480
            Width           =   11295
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
            TabIndex        =   87
            Top             =   1440
            Width           =   1065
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
            Index           =   8
            Left            =   -74160
            TabIndex        =   86
            Top             =   1440
            Width           =   465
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
            TabIndex        =   85
            Top             =   1440
            Width           =   2205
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
            TabIndex        =   84
            Top             =   1440
            Width           =   915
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
            TabIndex        =   83
            Top             =   1440
            Width           =   2355
         End
         Begin VB.Label Label25 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "P.M. Frequency"
            Height          =   195
            Left            =   3885
            TabIndex        =   82
            Top             =   3120
            Width           =   1305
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
            TabIndex        =   81
            Top             =   1545
            Width           =   1695
         End
         Begin VB.Shape Shape15 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   4515
            Left            =   -74880
            Top             =   1080
            Width           =   11295
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Response"
            Height          =   195
            Left            =   240
            TabIndex        =   80
            Top             =   3480
            Width           =   825
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Resolution"
            Height          =   195
            Left            =   3840
            TabIndex        =   79
            Top             =   3480
            Width           =   885
         End
         Begin VB.Label Label26 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "OLSR"
            Height          =   195
            Left            =   240
            TabIndex        =   78
            Top             =   2460
            Width           =   465
         End
         Begin VB.Label Label49 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Billing Value"
            Height          =   195
            Left            =   3880
            TabIndex        =   77
            Top             =   2445
            Width           =   1050
         End
         Begin VB.Shape Shape16 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   1350
            Left            =   240
            Top             =   4680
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
            TabIndex        =   76
            Top             =   4740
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
            TabIndex        =   75
            Top             =   4740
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
            TabIndex        =   74
            Top             =   4740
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
            TabIndex        =   73
            Top             =   4740
            Width           =   345
            WordWrap        =   -1  'True
         End
      End
      Begin VB.Label lblHeading 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000004&
         Caption         =   "AMC MAPPING"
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
         Left            =   4920
         TabIndex        =   106
         Top             =   150
         Width           =   1485
      End
      Begin VB.Label lblReq 
         AutoSize        =   -1  'True
         Caption         =   "Required"
         Height          =   195
         Index           =   0
         Left            =   480
         TabIndex        =   105
         Top             =   6840
         Width           =   765
      End
      Begin VB.Label lblCustomer 
         AutoSize        =   -1  'True
         Caption         =   "Enquiry ID"
         Height          =   195
         Index           =   0
         Left            =   2880
         TabIndex        =   104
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
         TabIndex        =   103
         Top             =   6720
         Width           =   105
      End
      Begin VB.Shape Shape1 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   7050
         Left            =   120
         Top             =   105
         Width           =   11775
      End
   End
   Begin VB.Frame fraPanel 
      BorderStyle     =   0  'None
      Height          =   7215
      Left            =   0
      TabIndex        =   107
      Top             =   0
      Width           =   12015
      Begin VB.CommandButton cmdAction 
         Caption         =   "View"
         Enabled         =   0   'False
         Height          =   255
         Index           =   3
         Left            =   6339
         Style           =   1  'Graphical
         TabIndex        =   113
         Top             =   480
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Close"
         Height          =   255
         Index           =   5
         Left            =   10485
         Style           =   1  'Graphical
         TabIndex        =   112
         Top             =   480
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Map"
         Height          =   255
         Index           =   4
         Left            =   8412
         Style           =   1  'Graphical
         TabIndex        =   111
         Top             =   480
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Delete"
         Enabled         =   0   'False
         Height          =   255
         Index           =   2
         Left            =   4266
         Style           =   1  'Graphical
         TabIndex        =   110
         Top             =   480
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Modify"
         Enabled         =   0   'False
         Height          =   255
         Index           =   1
         Left            =   2193
         Style           =   1  'Graphical
         TabIndex        =   109
         Top             =   480
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Insert"
         Enabled         =   0   'False
         Height          =   255
         Index           =   0
         Left            =   120
         Style           =   1  'Graphical
         TabIndex        =   108
         Top             =   480
         Width           =   1000
      End
      Begin MSComctlLib.ListView lvwAmc 
         Height          =   6255
         Left            =   120
         TabIndex        =   114
         Top             =   960
         Width           =   11655
         _ExtentX        =   20558
         _ExtentY        =   11033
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
      Begin VB.Label lblFormHeading 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "AMC"
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   0
         TabIndex        =   115
         Top             =   0
         Width           =   11475
      End
   End
End
Attribute VB_Name = "frmMappedAMC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Program for Installation Form
'Programmer    :    Joseph John
'Date Created  :    06-Jan-2003
'Date Completed:    06-Jan-2003

Option Explicit
Dim blnValidateFlag As Boolean
Dim strMode As String
Dim strArrCtrl() As String

Private Sub cmdAction_Click(Index As Integer)
Call doClear(Me)

cboPmFrequency.ListIndex = -1
cboResponse.ListIndex = -1
cboResolution.ListIndex = -1
txtLocNo(0) = 1
       
Select Case Index
       Case 0
            
       Case 1
'            If lvwAmc.SelectedItem Is Nothing Then Exit Sub
'            strMode = "MODIFY"
'            If doValidateContract Then
'               Call doLoadrecord
'               fraAMCType.Visible = True
'            End If
       Case 4
            If lvwAmc.SelectedItem Is Nothing Then Exit Sub
            strMode = "MAP"
            Call doLoadRecord
            fraAMCType.Visible = True
            lvwAmc.Enabled = True
       Case 5
            Unload Me
            Exit Sub
       End Select
       
       lblHeading.Caption = strMode
End Sub

Private Function doLoadRecord()
Dim adrsHeader As New ADODB.Recordset
Dim adrsDtls As New ADODB.Recordset
Dim adrsBill As New ADODB.Recordset
Dim adrsLocBill As New ADODB.Recordset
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
        " a.T_OlsrFlag,a.N_BillAmount,b.T_CustName,c.T_AreaName,d.T_DeptName FROM Tbl_Amc_Header_Map as a,tbl_CustName as b, " & _
        " tbl_CustArea as c,tbl_CustDept as d,Tbl_billing_type as e WHERE a.T_CustCode = b.T_CustCode  " & _
        " AND  a.T_AreaCode = c.T_AreaCode  AND  a.T_DeptCode = d.T_DeptCode  AND  " & _
        " a.N_BillType=e.T_BillType AND a.T_AMCContractNumber = '" & strConNo & "'"
        
    
    Call doSqlSelect(strsql, adrsHeader)
    
    'Loading The Detail
    strsql = " Select a.N_AmcConfigSNo,a.n_recordid,a.N_Conversionrecordid,a.N_ConfigSno," & _
        " a.T_Conversiontype,a.T_Contracttype,a.T_Olsr,a.T_MachineModelname,a.T_Machinenumber, " & _
        " a.T_Configuration,a.T_OriginatingAName,a.T_SupportingAName,a.T_CustAddr, " & _
        " a.T_AreaCode,a.T_DeptCode,a.T_RenewalFlag,a.T_OlsrFlag,a.T_conflag,a.D_Condate," & _
        " d.t_mtype,d.t_vendorname,d.t_flag    FROM   " & _
        " Tbl_Amc_Detail_Map as a,Tbl_machine_model as d," & _
        " Tbl_Amc_Header_Map as e  Where  e.T_AMCContractNumber = '" & strConNo & "'  AND " & _
        " a.n_recordid = e.n_recordid AND " & _
        " a.T_MachineModelname = d.T_MachineModelname  " & _
        " ORDER BY  a.N_AmcConfigSNo  "
    strsql = strsql & " UNION  "
    strsql = strsql & " Select a.N_AmcConfigSNo,a.n_recordid,a.N_Conversionrecordid,a.N_ConfigSno," & _
        " a.T_Conversiontype,a.T_Contracttype,a.T_Olsr,a.T_MachineModelname,a.T_Machinenumber, " & _
        " a.T_Configuration,a.T_OriginatingAName,a.T_SupportingAName,a.T_CustAddr, " & _
        " a.T_AreaCode,a.T_DeptCode,a.T_RenewalFlag,a.T_OlsrFlag,a.T_conflag,a.D_Condate," & _
        " '' as t_mtype,'' as t_vendorname,'' as t_flag    FROM   " & _
        " Tbl_Amc_Detail_Map as a,Tbl_Amc_Header_Map as e " & _
        " Where  e.T_AMCContractNumber = '" & strConNo & "' AND a.n_recordid = e.n_recordid " & _
        " AND (a.T_MachineModelname = '' OR  a.T_MachineModelname Is Null)  " & _
        " ORDER BY  a.N_AmcConfigSNo  "


    Call doSqlSelect(strsql, adrsDtls)
    
    
    strsql = " Select a.N_AmcConfigSNo,a.n_recordid,a.T_ServiceType,a.D_AMCStartDate," & _
             " a.D_AMCExpiryDate,a.N_AMCPeriod,b.T_MachineModelname,b.T_Machinenumber, " & _
             " b.T_HostId  FROM tbl_Amc_Sun_Map as a,Tbl_Amc_Detail_Map as b, " & _
             " Tbl_Amc_Header_Map as c   Where  c.T_AMCContractNumber ='" & strConNo & "'  AND " & _
             " c.n_recordid = b.n_recordid AND  a.n_recordid = b.n_recordid AND  " & _
             " a.N_AmcConfigSNo = b.N_AmcConfigSNo ORDER BY  a.N_AmcConfigSNo "
    
    Call doSqlSelect(strsql, adrsSun)
    
    If adrsHeader.RecordCount > 0 Then
       adrsHeader.MoveFirst
       If adrsHeader("n_recordid") <> "" Then txtAmcContractNumber.Tag = adrsHeader("n_recordid")
       txtAmcContractNumber = strConNo
       If adrsHeader("D_AMCContractDate") <> "" Then dtpAmcDate = adrsHeader("D_AMCContractDate")
'       If adrsHeader("T_CustCode") <> "" Then lblCustName.Tag = adrsHeader("T_CustCode")
       If adrsHeader("T_CustName") <> "" Then txtHoCustomerName = adrsHeader("T_CustName")
'       If adrsHeader("T_AreaCode") <> "" Then lblArea.Tag = adrsHeader("T_AreaCode")
       If adrsHeader("T_AreaName") <> "" Then txtHoArea = adrsHeader("T_AreaName")
'       If adrsHeader("T_DeptCode") <> "" Then lblDept.Tag = adrsHeader("T_DeptCode")
       If adrsHeader("T_DeptName") <> "" Then txtHoDept = adrsHeader("T_DeptName")
       If adrsHeader("T_POReference") <> "" Then txtPOReference = adrsHeader("T_POReference")
       If adrsHeader("D_AMCStartDate") <> "" Then txtAmcStartDate = Format(adrsHeader("D_AMCStartDate"), "dd-MMM-yy")
       If adrsHeader("D_AMCExpiryDate") <> "" Then dtpAmcEndDate = adrsHeader("D_AMCExpiryDate")
       If adrsHeader("N_AMCContractValue") <> "" Then txtContractValue = adrsHeader("N_AMCContractValue")
       If adrsHeader("N_AMCPeriod") <> "" Then txtNoOfMonths = adrsHeader("N_AMCPeriod")
       If adrsHeader("BillType") <> "" Then txtPayMode = adrsHeader("BillType")
       If adrsHeader("T_SLAType") <> "" Then
          If adrsHeader("T_SLAType") = "N" Then cboSlaType.ListIndex = 0
          If adrsHeader("T_SLAType") = "S" Then cboSlaType.ListIndex = 1
       End If
       If adrsHeader("T_OlsrFlag") <> "" Then
          If adrsHeader("T_OlsrFlag") = "Y" Then txtOlsr = "Yes"
          If adrsHeader("T_OlsrFlag") = "N" Then txtOlsr = "No"
       End If
'       If adrsHeader("N_BillAmount") <> "" Then txtBillValue = adrsHeader("N_BillAmount")
       
       If adrsHeader("T_PMFrequency") <> "" Then cboPmFrequency = adrsHeader("T_PMFrequency")
       If adrsHeader("T_Remarks") <> "" Then txtSpecialCommitment = adrsHeader("T_Remarks")
       If adrsHeader("T_SLARemarks") <> "" Then txtSlaRemarks = adrsHeader("T_SLARemarks")
       If adrsHeader("D_PODate") <> "" Then dtpPODate = adrsHeader("D_PODate")
       
       If adrsHeader("T_response") <> "" Then cboResponse = adrsHeader("T_response") Else cboResponse.ListIndex = -1
       If adrsHeader("T_resolution") <> "" Then cboResolution = adrsHeader("T_resolution") Else cboResolution.ListIndex = -1
           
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
                 
                 If adrsDtls("t_flag") <> "" Then
                   If adrsDtls("t_flag") = "M" Then .TextMatrix(iLoop, 16) = "Machine"
                   If adrsDtls("t_flag") = "P" Then .TextMatrix(iLoop, 16) = "Peripheral"
                   If adrsDtls("t_flag") = "S" Then .TextMatrix(iLoop, 16) = "Software"
                 End If

                 .TextMatrix(iLoop, 17) = ""  'customer area
                 .TextMatrix(iLoop, 14) = ""  ' customer area
                 
                 .TextMatrix(iLoop, 18) = ""  ' customer dept code
                 .TextMatrix(iLoop, 15) = ""  ' customer dept
                    
                 If adrsDtls("N_ConfigSno") <> "" Then .TextMatrix(iLoop, 19) = adrsDtls("N_ConfigSno")
       
                 .Row = iLoop
                 .Col = 2
                 Set msfEntryDtl.CellPicture = LoadPicture(App.Path & "\PIC\Help.bmp")
                 adrsDtls.MoveNext
            End With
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

Private Function doAddLocCtrls()
Dim intIndx As Integer
intIndx = txtLoc.Count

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

Private Sub cmdCancel_Click()
    fraAMCType.Visible = False
    Call doRemoveCntrl
    Call doDelLocCntrl
    msfEntryDtl.Rows = 1
    msfSundtls.Rows = 1
End Sub

Private Function doDelLocCntrl()
Dim iLoop As Integer
    txtLocNo(0) = 1
    txtLoc(0) = ""
    txtAmt(0) = ""
    txtBillLoc(0) = ""
          
    If txtLoc.Count > 1 Then
       For iLoop = 1 To txtLoc.Count - 1
           Unload txtLocNo(iLoop)
           Unload txtLoc(iLoop)
           Unload txtAmt(iLoop)
           Unload txtBillLoc(iLoop)
           Unload lblLocAdd(iLoop)
           Unload lblLocDelete(iLoop)
       Next iLoop
    End If
    VScrollLoc.Height = txtLoc(0).Height
    PctLocInner.Top = 0

End Function

Private Sub cmdOk_Click()

Dim dblAmount As Double
Dim dblLocAmount As Double
Dim iLoop As Integer
Dim jLoop As Integer
    
    dblAmount = 0
    If getformValidate(Me, txtCustomerName, txtPayMode, txtContractValue, txtOlsr, txtBillValue, txtNoOfMonths) = False Then
       SSTAmc.Tab = 0
       Exit Sub
    End If
        
    For iLoop = 0 To txtLoc.Count - 1
        If txtBillLoc(iLoop).Tag = udtsourceInfo.strSourceID Then dblLocAmount = dblLocAmount + Val(txtAmt(iLoop))
    Next iLoop

    If dblLocAmount < Val(txtBillValue) Then
       Call doMsgDisplay("ASSL9999", "Total Amount Should Be Equal To Billing Amount")
       If txtAmt(txtAmt.Count - 1).Enabled = True Then txtAmt(txtAmt.Count - 1).SetFocus
       Exit Sub
    End If
    
    
'    If msfEntryDtl.Rows = 1 Then
'       Call doMsgDisplay("ASSL9999", "Enter The Machine Details")
'       SSTAmc.Tab = 1
'       Exit Sub
'    End If
    
    For iLoop = 1 To msfEntryDtl.Rows - 1
        If msfEntryDtl.TextMatrix(iLoop, 14) = "" Then
           Call doMsgDisplay("ASSL9999", "Enter The Customer Area Of Record " & iLoop)
           Exit Sub
        End If
    Next iLoop
    If Mid(txtPayMode, 1, 2) = "PP" And Val(txtBillValue) > 0 Then
       For iLoop = 0 To txtFrDate.Count - 1
           If Trim(txtFrDate(iLoop)) = "" Then
              Call doMsgDisplay("ASSL2025", "From Date")
              SSTAmc.Tab = 2
              If txtFrDate(iLoop).Enabled = True Then txtToDate(iLoop).SetFocus
              Exit Sub
           ElseIf Trim(txtToDate(iLoop)) = "" Then
              Call doMsgDisplay("ASSL2025", "To Date")
              SSTAmc.Tab = 2
              If txtToDate(iLoop).Enabled = True Then txtToDate(iLoop).SetFocus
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
           If txtAmount(txtAmount.Count - 1).Enabled = True Then txtAmount(txtAmount.Count - 1).SetFocus
           Exit Sub
        End If
        If Format(txtToDate(txtAmount.Count - 1), glblDateFormat) <> Format(dtpAmcEndDate, glblDateFormat) Then
           Call doMsgDisplay("ASSL9999", "Max Date Should Be Equal To " & Format(dtpAmcEndDate, glblDateFormat))
           If txtToDate(txtAmount.Count - 1).Enabled = True Then txtToDate(txtAmount.Count - 1).SetFocus
           Exit Sub
        End If
    End If
    
    
    If strMode = "INSERT" Then
       If doDbInsert = True Then
          Call doMsgDisplay("ASSL2015", "Mapped")
          Call doLoadData("SeverDate")
       Else
          Exit Sub
       End If
    
    End If
    
    fraAMCType.Visible = False
    Call doRemoveCntrl
    Call doDelLocCntrl
    msfEntryDtl.Rows = 1
    msfSundtls.Rows = 1
    
End Sub

Private Function doDbInsert() As Boolean
Dim iLoop As Integer
Dim strsql As String
Dim strSlaType As String
Dim strOlsrFlag As String
Dim strConFlag As String

    If cboSlaType.ListIndex = 0 Then strSlaType = "N"
    If cboSlaType.ListIndex = 1 Then strSlaType = "S"

    On Error GoTo ERR_HANDLER
    adcnDb.BeginTrans
    
    If strMode = "INSERT" Then
       
    
    strsql = " Insert InTo Tbl_Amc_Header (n_recordid,T_AMCContractNumber,D_AMCContractDate," & _
             " T_CustCode,T_AreaCode,T_DeptCode,T_CustName,T_AreaName,T_DeptName," & _
             " T_POReference,D_AMCStartDate," & _
             " D_AMCExpiryDate,N_AMCContractValue,N_AMCPeriod,N_BillType,T_SLAType," & _
             " T_PMFrequency,T_Remarks,T_SLARemarks,T_response,T_resolution,D_updateddate, " & _
             " T_OlsrFlag,N_BillAmount "
    If Trim(txtPOReference) <> "" Then strsql = strsql & ",D_PODate "
    strsql = strsql & ",T_sourceid ,T_year )  VALUES (" & txtAmcContractNumber.Tag & "," & _
             " '" & Trim(txtAmcContractNumber) & "'," & _
             " " & glblDateConnect & Format(dtpAmcDate, glblDateFormat) & glblDateConnect & " ," & _
             " '" & lblCustName.Tag & "','" & lblArea.Tag & "','" & lblDept.Tag & "', " & _
             " '" & txtCustomerName & "','" & txtDept & "','" & txtArea & "','" & txtPOReference & "'," & _
             " " & glblDateConnect & Format(dtpAmcStartDate, glblDateFormat) & glblDateConnect & " ," & _
             " " & glblDateConnect & Format(dtpAmcEndDate, glblDateFormat) & glblDateConnect & " ," & _
             " " & Val(txtContractValue) & "," & Val(txtNoOfMonths) & ",'" & Mid(txtPayMode, 1, 2) & "'," & _
             " '" & strSlaType & "','" & cboPmFrequency & "'," & _
             " '" & Trim(txtSpecialCommitment) & "','" & Trim(txtSlaRemarks) & "', " & _
             " '" & cboResponse & "','" & cboResolution & "'," & _
             " " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & ", " & _
             " '" & Mid(cboOLSR, 1, 1) & "'," & txtBillValue & " "
             
    If Trim(txtPOReference) <> "" Then strsql = strsql & " ," & glblDateConnect & Format(dtpPODate, glblDateFormat) & glblDateConnect & " "
    strsql = strsql & ",'" & udtsourceInfo.strSourceID & "','" & year(glblServerDate) & "')"
    
    If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER

    For iLoop = 1 To msfEntryDtl.Rows - 1
             
        If msfEntryDtl.TextMatrix(iLoop, 10) = msfEntryDtl.TextMatrix(iLoop, 11) Then strOlsrFlag = "1"
        If msfEntryDtl.TextMatrix(iLoop, 10) <> msfEntryDtl.TextMatrix(iLoop, 11) Then strOlsrFlag = "2"
        
        strsql = " Insert InTo Tbl_Amc_Detail ( N_AmcConfigSNo,n_recordid,N_Conversionrecordid," & _
             " N_ConfigSno,T_Conversiontype,T_Contracttype,T_Olsr,T_MachineModelname," & _
             " T_Machinenumber,T_Configuration,T_OriginatingAName,T_SupportingAName," & _
             " T_CustAddr,T_AreaCode,T_DeptCode,T_RenewalFlag,T_OlsrFlag,T_conflag,T_sourceid," & _
             " T_year,T_HostId ) VALUES  (" & iLoop & "," & txtAmcContractNumber.Tag & ", " & _
             " " & Val(msfEntryDtl.TextMatrix(iLoop, 1)) & ", " & _
             " " & Val(msfEntryDtl.TextMatrix(iLoop, 19)) & ", " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 3) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 4) & "', " & _
             " 'N', '" & msfEntryDtl.TextMatrix(iLoop, 7) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 9) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 8) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 10) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 11) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 12) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 17) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 18) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 13) & "','" & strOlsrFlag & "'," & _
             " 'N','" & udtsourceInfo.strSourceID & "','" & year(glblServerDate) & "', " & _
             " '" & msfEntryDtl.TextMatrix(iLoop, 21) & "' )"
            
        If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER
        
        'In Case Of A2A Update Installation Table
        If msfEntryDtl.TextMatrix(iLoop, 3) = "S2S" Then
           strsql = " Update  Tbl_Amc_Detail Set T_conflag ='CON' ,T_year = '" & year(glblServerDate) & "', " & _
                    " D_Condate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " " & _
                    " Where  n_recordid = " & Val(msfEntryDtl.TextMatrix(iLoop, 1)) & " AND " & _
                    " N_AmcConfigSNo = " & Val(msfEntryDtl.TextMatrix(iLoop, 19)) & " "
           Call doSqlUpdate(strsql)
           
           strsql = " Update  Tbl_Amc_Header D_updateddate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & "," & _
                    " T_year = '" & year(glblServerDate) & "'  Where  " & _
                    " n_recordid = " & Val(msfEntryDtl.TextMatrix(iLoop, 1)) & ""
           Call doSqlUpdate(strsql)
           
        'In Case of W2S Update amc Table
        ElseIf msfEntryDtl.TextMatrix(iLoop, 3) = "W2S" Then
            strsql = " Update  Tbl_installation_OldConfiguration Set T_conflag ='CON' ,T_year = '" & year(glblServerDate) & "', " & _
                     " D_condate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " " & _
                     " Where  n_recordid = " & Val(msfEntryDtl.TextMatrix(iLoop, 1)) & " AND " & _
                     " N_ICConfigNo = " & Val(msfEntryDtl.TextMatrix(iLoop, 19)) & " "
            Call doSqlUpdate(strsql)
            
            strsql = " Update  Tbl_installation D_updateddate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & "," & _
                    " T_year = '" & year(glblServerDate) & "'  Where  " & _
                    " n_recordid = " & Val(msfEntryDtl.TextMatrix(iLoop, 1)) & ""
            Call doSqlUpdate(strsql)
        
        End If
    Next iLoop
    
    For iLoop = 0 To txtBillSNo.Count - 1
        strsql = " Insert InTo Tbl_AMC_Billing (N_BillingNo,n_recordid,D_From,D_To,D_DueDate," & _
             " N_Amount,T_sourceid, T_year ) VALUES (" & txtBillSNo(iLoop) & "," & txtAmcContractNumber.Tag & ", " & _
             " " & glblDateConnect & Format(txtFrDate(iLoop), glblDateFormat) & glblDateConnect & " ," & _
             " " & glblDateConnect & Format(txtToDate(iLoop), glblDateFormat) & glblDateConnect & " ," & _
             " " & glblDateConnect & Format(txtPayDate(iLoop), glblDateFormat) & glblDateConnect & " ," & _
             " " & Val(txtAmount(iLoop)) & ",'" & udtsourceInfo.strSourceID & "','" & year(glblServerDate) & "')"
        If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER
    
    Next iLoop
        
    For iLoop = 0 To txtLoc.Count - 1
        strsql = " Insert InTo tbl_Amc_LocBill (n_recordid,n_srno,T_Location,T_LocCode," & _
             " N_BillAmt,T_BillLocation,T_BillLocationCode,T_sourceid,T_year) VALUES " & _
             " (" & txtAmcContractNumber.Tag & "," & txtLocNo(iLoop).Tag & ", " & _
             " '" & txtLoc(iLoop) & "', '" & txtLoc(iLoop).Tag & "'," & txtAmt(iLoop) & "," & _
             " '" & txtBillLoc(iLoop) & "','" & txtBillLoc(iLoop).Tag & "'," & _
             " '" & udtsourceInfo.strSourceID & "','" & year(glblServerDate) & "')"
             
        If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER
    Next iLoop
    
    If msfSundtls.Rows > 1 Then
       For iLoop = 1 To msfSundtls.Rows - 1
           strsql = " Insert InTo tbl_Amc_Sun (N_srno,N_AmcConfigSNo,n_recordid," & _
                    " T_ServiceType,D_AMCStartDate,D_AMCExpiryDate,N_AMCPeriod )" & _
                    " VALUES  (" & iLoop & "," & msfSundtls.TextMatrix(iLoop, 1) & ", " & _
                    " " & Val(txtAmcContractNumber.Tag) & ",'" & msfSundtls.TextMatrix(iLoop, 6) & "'," & _
                    " " & glblDateConnect & Format(msfSundtls.TextMatrix(iLoop, 7), glblDateFormat) & glblDateConnect & " ," & _
                    " " & glblDateConnect & Format(msfSundtls.TextMatrix(iLoop, 9), glblDateFormat) & glblDateConnect & " ," & _
                    " " & msfSundtls.TextMatrix(iLoop, 8) & ") "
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



Private Sub cmdsubmit_Click()
    
    If getformValidate(Me, txtOrgLoc, txtSupLoc, txtCustArea, txtAddress, cboAmc, txtQty) = False Then Exit Sub
    If cboAmc.ListIndex <> 3 Then
       If getformValidate(Me, cboProdCat, txtPrdType, txtPrdMake, txtPrdModel) = False Then Exit Sub
    End If
    Call doAddFlexGrid(txtConfiguration.Tag)
    Call doCleartext
    fraCtlDtl.Enabled = False
    
End Sub

Private Function doCleartext()
    cboAmc.ListIndex = -1
    cboProdCat.ListIndex = -1
    txtPrdType = ""
    txtPrdMake = ""
    txtPrdModel = ""
    txtConfiguration = ""
    txtOrgLoc = ""
    txtSupLoc = ""
    txtAddress = ""
    txtCustArea = ""
    txtCustDept = ""
    txtQty = ""
    lblCustArea.Tag = ""
    lblCustDept.Tag = ""
    
End Function

Private Function doAddFlexGrid(iLoop As Integer)
   
    With msfEntryDtl
                  
         .TextMatrix(iLoop, 4) = cboAmc
         .TextMatrix(iLoop, 5) = txtPrdType
         .TextMatrix(iLoop, 6) = txtPrdMake
         .TextMatrix(iLoop, 7) = txtPrdModel
         .TextMatrix(iLoop, 8) = txtConfiguration
         .TextMatrix(iLoop, 9) = ""
         
         .TextMatrix(iLoop, 10) = txtOrgLoc
         .TextMatrix(iLoop, 11) = txtSupLoc
         .TextMatrix(iLoop, 12) = txtAddress
'         .TextMatrix(iLoop, 13) = strRenFlag
         .TextMatrix(iLoop, 14) = txtCustArea
         .TextMatrix(iLoop, 15) = txtCustDept
         .TextMatrix(iLoop, 16) = cboProdCat
         .TextMatrix(iLoop, 17) = lblCustArea.Tag
         .TextMatrix(iLoop, 18) = lblCustDept.Tag
    End With

End Function

Private Sub Form_Load()
    Call doFormSettings(Me)
    Call doGridEntrySet
    Call doLoadList
    Call doGridSunDtl
    Call doLoadData
        
'    dtpAmcStartDate = glblServerDate
'    dtpAmcStartDate.CustomFormat = "dd-MMM-yy"
    dtpAmcDate.CustomFormat = "dd-MMM-yy"
    dtpAmcEndDate.CustomFormat = "dd-MMM-yy"
    dtpPODate.CustomFormat = "dd-MMM-yy"
    dtpPODate = glblServerDate
    fraCtlDtl.Enabled = False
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
     .Cols = 22
     
     For iLoop = 0 To 21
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
     .ColWidth(10) = 1700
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
     .Text = "COnSrNo"

     .Col = 21
     .ColWidth(21) = 0
     .Text = "Host Id"
         
End With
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

Private Sub doLoadData(Optional strCon As String)
Dim adrsMap As New ADODB.Recordset
Dim lstItem As ListItem
Dim strRecordId As String
Dim strsql As String

    strsql = " Select N_recordid,T_Custname,T_AreaName,T_DeptName,D_AMCContractDate," & _
             " T_AMCContractNumber,N_BillType,N_AMCContractValue,'N' as Flag  " & _
             " From Tbl_Amc_Header_Map where T_AMCContractNumber not in (Select " & _
             " T_AMCContractNumber from  Tbl_Amc_Header) "
    
    strsql = strsql & " UNION "

    strsql = strsql & " Select a.N_recordid,a.T_Custname,a.T_AreaName,a.T_DeptName," & _
             " a.D_AMCContractDate,a.T_AMCContractNumber,a.N_BillType,a.N_AMCContractValue," & _
             "'Y' as Flag  From Tbl_Amc_Detail_Map as b, Tbl_Amc_Header_Map as a," & _
             " Tbl_Amc_Detail as c, Tbl_Amc_Header as d where a.n_recordid = d.n_recordid " & _
             " And  a.n_recordid = b.n_recordid and  b.n_recordid = c.n_recordid  " & _
             " And b.N_AmcConfigSNo not in(select N_AmcConfigSNo  From Tbl_Amc_Detail  " & _
             " Where n_recordid = b.n_recordid)"

    Call doSqlSelect(strsql, adrsMap)

lvwAmc.ListItems.Clear
If adrsMap.RecordCount > 0 Then
   adrsMap.MoveFirst
   Do Until adrsMap.EOF
      With lvwAmc
           Set lstItem = .ListItems.Add(, , adrsMap.AbsolutePosition)
           If Not IsNull(adrsMap("T_CustName")) Then lstItem.SubItems(1) = adrsMap("T_CustName")
           If Not IsNull(adrsMap("T_AreaName")) Then lstItem.SubItems(2) = adrsMap("T_AreaName")
           If Not IsNull(adrsMap("D_AMCContractDate")) Then lstItem.SubItems(3) = Format(adrsMap("D_AMCContractDate"), glblDateFormat)
           If Not IsNull(adrsMap("T_AMCContractNumber")) Then lstItem.SubItems(4) = adrsMap("T_AMCContractNumber")
           If Not IsNull(adrsMap("N_BillType")) Then lstItem.SubItems(5) = adrsMap("N_BillType")
           If Not IsNull(adrsMap("N_AMCContractValue")) Then lstItem.SubItems(6) = adrsMap("N_AMCContractValue")
           adrsMap.MoveNext

      End With
   Loop
'   lvwAmc.SetFocus
Else
   Call doMsgDisplay("ASSL2006")
End If
Set adrsMap = Nothing
Set lstItem = Nothing
End Sub

Private Function doLoadList()
Dim adrsPayMode As New ADODB.Recordset
Dim adrsSerType As New ADODB.Recordset
Dim adrsFrequency As New ADODB.Recordset
Dim strsql As String
Dim iLoop As Integer
Dim jLoop As Integer
jLoop = 0
   
    strsql = "Select T_PMFrequency,N_recordid From tbl_PMFrequency Order By N_recordid "
    Call doSqlSelect(strsql, adrsFrequency)
    
    Call doDataListAdd(adrsFrequency, cboPmFrequency, "T_PMFrequency")
    Call doUserListadd(cboSlaType, "Std Agreement", "24X7 Agreement")
    Call doUserListadd(cboProdCat, "Machine", "Peripheral", "Software")
    Call doUserListadd(cboAmc, "AMC", "ASC", "TPM", "FMS")
    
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
    cboSlaType.ListIndex = 0

End Function

Private Sub imgHelpCustArea_Click()
    Call doSelArea(True)
End Sub

Private Function doSelArea(blnFlag As Boolean)
Dim strsql As String
    strsql = " Select T_AreaName,T_AreaCode FROM tbl_CustArea Order By T_AreaName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Area List", Replace(Trim(txtCustArea), "'", "''"), blnFlag)
    txtCustArea.Text = strSelName
    lblCustArea.Tag = strSelCode
    
End Function

Private Sub imgHelpCustDept_Click()
    Call doSelDept(True)
End Sub


Private Function doSelDept(blnFlag As Boolean)
Dim strsql As String
    strsql = " Select T_DeptName,T_DeptCode FROM tbl_CustDept Order By T_DeptName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Department List", Replace(Trim(txtCustDept), "'", "''"), blnFlag)
    txtCustDept = strSelName
    lblCustDept.Tag = strSelCode
    
End Function

Private Sub imgHelpManage_Click()
    Call doSelCustomer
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

Private Sub lstCommon_Click()

   If lstCommon.SelectedItem Is Nothing Then Exit Sub
   txtCustomerName = lstCommon.SelectedItem
   txtDept = lstCommon.SelectedItem.SubItems(1)
   txtArea = lstCommon.SelectedItem.SubItems(2)
    
   lblCustName.Tag = lstCommon.SelectedItem.SubItems(3)
   lblDept.Tag = lstCommon.SelectedItem.SubItems(4)
   lblArea.Tag = lstCommon.SelectedItem.SubItems(5)
   
End Sub

Private Sub lstCommon_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
   lstCommon.SortKey = ColumnHeader.Index - 1
   lstCommon.Sorted = True
End Sub

Private Sub msfEntryDtl_Click()
    If msfEntryDtl.Col = 2 And msfEntryDtl.Row > 0 Then
       Call doAssignDtls
       fraCtlDtl.Enabled = True
    End If
End Sub

Private Function doAssignDtls()
Dim iLoop As Integer

    With msfEntryDtl
         iLoop = .Row
         txtConfiguration.Tag = .Row
         If Trim(.TextMatrix(iLoop, 4)) <> "" Then cboAmc = .TextMatrix(iLoop, 4)
         If Trim(.TextMatrix(iLoop, 16)) <> "" Then cboProdCat = .TextMatrix(iLoop, 16)
         
         txtQty = 1
         txtPrdType = .TextMatrix(iLoop, 5)
         txtPrdMake = .TextMatrix(iLoop, 6)
         txtPrdModel = .TextMatrix(iLoop, 7)
         txtConfiguration = .TextMatrix(iLoop, 8)
'         txtmcno = .TextMatrix(iLoop, 9)
         
         txtOrgLoc = .TextMatrix(iLoop, 10)
         txtSupLoc = .TextMatrix(iLoop, 11)
         txtAddress = .TextMatrix(iLoop, 12)
         txtCustArea = .TextMatrix(iLoop, 14)
         txtCustDept = .TextMatrix(iLoop, 15)
         
    End With
End Function

Private Sub txtBillValue_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 Then Call doRemoveCntrl
End Sub

Private Sub txtBillValue_LostFocus()
    Call doValidateMonth
End Sub

Private Sub txtCustArea_Validate(Cancel As Boolean)
    If Trim(txtCustArea) <> "" Then Call doSelArea(False)
End Sub

Private Function doValidateMonth()
Dim strPayMode As String
Dim intMonth As Integer
Dim intCount As Integer
Dim iLoop As Integer
Dim intPayDuration As Integer
Dim dtBiilDate As Date
Dim dtToDate As Date


dtBiilDate = txtAmcStartDate

If Val(txtContractValue) > 0 Then
   intMonth = Val(txtNoOfMonths)
   strPayMode = Mid(txtPayMode, 1, 2)
   If strPayMode = "QB" Or strPayMode = "QE" Then
      intPayDuration = 3
      intCount = intMonth / 3
   ElseIf strPayMode = "HB" Or strPayMode = "HE" Then
      intPayDuration = 6
      intCount = intMonth / 6
   ElseIf strPayMode = "YB" Then
      intPayDuration = 12
      intCount = intMonth / 12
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
End Function

Private Function doAddCtrls()
Dim intIndx As Integer
intIndx = txtBillSNo.Count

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
   VScrollBilling.Max = pctInner.Height - pctOuter.Height
End If
End Function

Private Function doLockCntrls(Index As Integer, blnFlag As Boolean)
'    txtFrDate(Index).Locked = blnFlag
    txtToDate(Index).Locked = blnFlag
    txtAmount(Index).Locked = blnFlag
    txtPayDate(Index).Locked = blnFlag
End Function


Private Function doRemoveCntrl()
Dim iLoop As Integer

    txtBillSNo(0) = ""
    txtFrDate(0) = ""
    txtToDate(0) = ""
    txtAmount(0) = ""
    txtPayDate(0) = ""
    
    If txtBillSNo.Count > 1 Then
       For iLoop = 1 To txtBillSNo.Count - 1
           Unload txtBillSNo(iLoop)
           Unload txtFrDate(iLoop)
           Unload txtToDate(iLoop)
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

