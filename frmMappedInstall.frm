VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Begin VB.Form frmMappedInstall 
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   7170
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
   ScaleHeight     =   7170
   ScaleWidth      =   11970
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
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
      Visible         =   0   'False
      Width           =   12255
      Begin VB.CommandButton cmdCancel 
         Appearance      =   0  'Flat
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   300
         Left            =   10440
         Style           =   1  'Graphical
         TabIndex        =   47
         Top             =   6660
         Width           =   1000
      End
      Begin VB.CommandButton cmdOk 
         Caption         =   "Ok"
         Height          =   300
         Left            =   9360
         Style           =   1  'Graphical
         TabIndex        =   46
         Top             =   6660
         Width           =   1000
      End
      Begin TabDlg.SSTab SSTInst 
         Height          =   6135
         Left            =   240
         TabIndex        =   48
         Top             =   480
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   10821
         _Version        =   393216
         TabHeight       =   520
         TabCaption(0)   =   "Warranty Details"
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Label25"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "Label6"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "Label1"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "lblArea"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "lblDept"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "Shape2"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "lblCustName"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "lblInstNo"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "Label5"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "Label7"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "imgHelpCustomer"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "Label42"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "Label17"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).Control(13)=   "lblSuppLoc"
         Tab(0).Control(13).Enabled=   0   'False
         Tab(0).Control(14)=   "lblOrgLoc"
         Tab(0).Control(14).Enabled=   0   'False
         Tab(0).Control(15)=   "Label38"
         Tab(0).Control(15).Enabled=   0   'False
         Tab(0).Control(16)=   "Label39"
         Tab(0).Control(16).Enabled=   0   'False
         Tab(0).Control(17)=   "Label8"
         Tab(0).Control(17).Enabled=   0   'False
         Tab(0).Control(18)=   "Label18"
         Tab(0).Control(18).Enabled=   0   'False
         Tab(0).Control(19)=   "Label20"
         Tab(0).Control(19).Enabled=   0   'False
         Tab(0).Control(20)=   "Label2"
         Tab(0).Control(20).Enabled=   0   'False
         Tab(0).Control(21)=   "Label22"
         Tab(0).Control(21).Enabled=   0   'False
         Tab(0).Control(22)=   "Label24"
         Tab(0).Control(22).Enabled=   0   'False
         Tab(0).Control(23)=   "Label15"
         Tab(0).Control(23).Enabled=   0   'False
         Tab(0).Control(24)=   "Label27"
         Tab(0).Control(24).Enabled=   0   'False
         Tab(0).Control(25)=   "lstCommon"
         Tab(0).Control(25).Enabled=   0   'False
         Tab(0).Control(26)=   "dtpDate"
         Tab(0).Control(26).Enabled=   0   'False
         Tab(0).Control(27)=   "dtpBranchOeDate"
         Tab(0).Control(27).Enabled=   0   'False
         Tab(0).Control(28)=   "cboPmFrequency"
         Tab(0).Control(28).Enabled=   0   'False
         Tab(0).Control(29)=   "cboSlaType"
         Tab(0).Control(29).Enabled=   0   'False
         Tab(0).Control(30)=   "txtArea"
         Tab(0).Control(30).Enabled=   0   'False
         Tab(0).Control(31)=   "txtDept"
         Tab(0).Control(31).Enabled=   0   'False
         Tab(0).Control(32)=   "cmdInsert"
         Tab(0).Control(32).Enabled=   0   'False
         Tab(0).Control(33)=   "txtCustomerName"
         Tab(0).Control(33).Enabled=   0   'False
         Tab(0).Control(34)=   "txtOeNo"
         Tab(0).Control(34).Enabled=   0   'False
         Tab(0).Control(35)=   "txtInstno"
         Tab(0).Control(35).Enabled=   0   'False
         Tab(0).Control(36)=   "txtSpecialCommitment"
         Tab(0).Control(36).Enabled=   0   'False
         Tab(0).Control(37)=   "txtOrgLoc"
         Tab(0).Control(37).Enabled=   0   'False
         Tab(0).Control(38)=   "txtSupLoc"
         Tab(0).Control(38).Enabled=   0   'False
         Tab(0).Control(39)=   "dtpOeDate"
         Tab(0).Control(39).Enabled=   0   'False
         Tab(0).Control(40)=   "txtbranchOeNo"
         Tab(0).Control(40).Enabled=   0   'False
         Tab(0).Control(41)=   "txtSearch"
         Tab(0).Control(41).Enabled=   0   'False
         Tab(0).Control(42)=   "txtHoCustomer"
         Tab(0).Control(42).Enabled=   0   'False
         Tab(0).Control(43)=   "txtHoDept"
         Tab(0).Control(43).Enabled=   0   'False
         Tab(0).Control(44)=   "txtHoArea"
         Tab(0).Control(44).Enabled=   0   'False
         Tab(0).Control(45)=   "txtSlaRemarks"
         Tab(0).Control(45).Enabled=   0   'False
         Tab(0).Control(46)=   "txtResolution"
         Tab(0).Control(46).Enabled=   0   'False
         Tab(0).Control(47)=   "txtResponse"
         Tab(0).Control(47).Enabled=   0   'False
         Tab(0).Control(48)=   "txtOrder"
         Tab(0).Control(48).Enabled=   0   'False
         Tab(0).Control(49)=   "dtpComDate"
         Tab(0).Control(49).Enabled=   0   'False
         Tab(0).ControlCount=   50
         TabCaption(1)   =   "Machine Details"
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Shape3"
         Tab(1).Control(1)=   "fraEntryDtl"
         Tab(1).Control(2)=   "fraCtlDtl"
         Tab(1).ControlCount=   3
         TabCaption(2)   =   "Sun Spectrum Details"
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "Shape8"
         Tab(2).Control(1)=   "msfSundtls"
         Tab(2).ControlCount=   2
         Begin MSComCtl2.DTPicker dtpComDate 
            Height          =   255
            Left            =   5160
            TabIndex        =   116
            Top             =   4575
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   450
            _Version        =   393216
            Enabled         =   0   'False
            Format          =   58851329
            CurrentDate     =   37806
         End
         Begin VB.TextBox txtOrder 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   2280
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   114
            ToolTipText     =   "Maximum Length 50"
            Top             =   4560
            Width           =   1680
         End
         Begin VB.TextBox txtResponse 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   2280
            MaxLength       =   50
            TabIndex        =   111
            Tag             =   "Originating Location"
            ToolTipText     =   "Maximum Length 50"
            Top             =   4265
            Width           =   1680
         End
         Begin VB.TextBox txtResolution 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   5160
            MaxLength       =   50
            TabIndex        =   110
            Tag             =   "Supporting Location"
            ToolTipText     =   "Maximum Length 50"
            Top             =   4265
            Width           =   1680
         End
         Begin VB.TextBox txtSlaRemarks 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   615
            Left            =   2280
            MultiLine       =   -1  'True
            TabIndex        =   108
            Top             =   5160
            Width           =   4575
         End
         Begin VB.TextBox txtHoArea 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   2280
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   104
            Tag             =   "Area Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   2415
            Width           =   4560
         End
         Begin VB.TextBox txtHoDept 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   2280
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   103
            Tag             =   "Department"
            ToolTipText     =   "Maximum Length 50"
            Top             =   2115
            Width           =   4560
         End
         Begin VB.TextBox txtHoCustomer 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   2280
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   102
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   1800
            Width           =   4560
         End
         Begin VB.TextBox txtSearch 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   8160
            MaxLength       =   50
            TabIndex        =   94
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   780
            Width           =   3120
         End
         Begin VB.TextBox txtbranchOeNo 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   2280
            TabIndex        =   14
            Tag             =   "Branch OE No"
            Top             =   3315
            Width           =   1695
         End
         Begin MSComCtl2.DTPicker dtpOeDate 
            Height          =   285
            Left            =   5160
            TabIndex        =   13
            Top             =   2970
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   503
            _Version        =   393216
            Enabled         =   0   'False
            Format          =   58851329
            CurrentDate     =   37601
         End
         Begin VB.TextBox txtSupLoc 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   5160
            MaxLength       =   50
            TabIndex        =   20
            Tag             =   "Supporting Location"
            ToolTipText     =   "Maximum Length 50"
            Top             =   3945
            Width           =   1680
         End
         Begin VB.TextBox txtOrgLoc 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   2280
            MaxLength       =   50
            TabIndex        =   19
            Tag             =   "Originating Location"
            ToolTipText     =   "Maximum Length 50"
            Top             =   3945
            Width           =   1680
         End
         Begin VB.TextBox txtSpecialCommitment 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   2280
            MaxLength       =   50
            TabIndex        =   17
            Tag             =   "Remarks"
            ToolTipText     =   "Enter Special Commitments"
            Top             =   4860
            Width           =   4575
         End
         Begin VB.TextBox txtInstno 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   2280
            Locked          =   -1  'True
            TabIndex        =   10
            Top             =   2715
            Width           =   1695
         End
         Begin VB.TextBox txtOeNo 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   285
            Left            =   2280
            TabIndex        =   12
            Tag             =   "OE No"
            ToolTipText     =   "Enter Purchase Order Reference Number"
            Top             =   3015
            Width           =   1695
         End
         Begin VB.TextBox txtCustomerName 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   2280
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   7
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   840
            Width           =   3240
         End
         Begin VB.CommandButton cmdInsert 
            Caption         =   "Insert"
            Height          =   285
            Left            =   5880
            Style           =   1  'Graphical
            TabIndex        =   60
            Top             =   825
            Width           =   960
         End
         Begin VB.TextBox txtDept 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   2280
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   8
            Tag             =   "Department"
            ToolTipText     =   "Maximum Length 50"
            Top             =   1160
            Width           =   4560
         End
         Begin VB.TextBox txtArea 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   2280
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   9
            Tag             =   "Area Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   1460
            Width           =   4560
         End
         Begin VB.ComboBox cboSlaType 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Left            =   2280
            Style           =   2  'Dropdown List
            TabIndex        =   16
            Tag             =   "SLA Type"
            ToolTipText     =   "Select Mode Of Payment"
            Top             =   3600
            Width           =   1695
         End
         Begin VB.Frame fraCtlDtl 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            Enabled         =   0   'False
            ForeColor       =   &H80000008&
            Height          =   2775
            Left            =   -74760
            TabIndex        =   51
            Top             =   555
            Width           =   11055
            Begin VB.TextBox txtHostId 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   285
               Left            =   5040
               MaxLength       =   35
               TabIndex        =   44
               Tag             =   "Host Id"
               Top             =   2355
               Width           =   1920
            End
            Begin VB.ComboBox cboInstallType 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               ForeColor       =   &H00000000&
               Height          =   315
               Left            =   1680
               Style           =   2  'Dropdown List
               TabIndex        =   43
               Tag             =   "Installation Type"
               Top             =   2340
               Width           =   1935
            End
            Begin VB.ComboBox cboProdCat 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               ForeColor       =   &H00000000&
               Height          =   315
               Left            =   1680
               Style           =   2  'Dropdown List
               TabIndex        =   24
               Tag             =   "Product Category"
               Top             =   525
               Width           =   1935
            End
            Begin VB.ComboBox cboCarryIn 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               ForeColor       =   &H00000000&
               Height          =   315
               Left            =   8760
               Style           =   2  'Dropdown List
               TabIndex        =   32
               Tag             =   "Component Or Carry In"
               Top             =   1080
               Width           =   2175
            End
            Begin VB.TextBox txtMcNumber 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               ForeColor       =   &H00FF0000&
               Height          =   285
               Left            =   8760
               TabIndex        =   38
               Tag             =   "M/C Number"
               Top             =   1740
               Width           =   2175
            End
            Begin VB.TextBox txtQty 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               ForeColor       =   &H00FF0000&
               Height          =   285
               Left            =   10440
               TabIndex        =   42
               Tag             =   "Quantity"
               Top             =   2040
               Width           =   495
            End
            Begin VB.ComboBox cboLocPurchase 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               ForeColor       =   &H00000000&
               Height          =   315
               Left            =   8760
               Style           =   2  'Dropdown List
               TabIndex        =   35
               Tag             =   "Local Purchase"
               Top             =   1425
               Width           =   2175
            End
            Begin VB.TextBox txtConfig 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   285
               Left            =   5040
               MaxLength       =   50
               TabIndex        =   28
               Tag             =   "Configuration"
               ToolTipText     =   "Maximum Length 50"
               Top             =   840
               Width           =   1920
            End
            Begin VB.TextBox txtmths 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               ForeColor       =   &H00FF0000&
               Height          =   285
               Left            =   5040
               TabIndex        =   40
               Tag             =   "No OF Months"
               Top             =   2040
               Width           =   1935
            End
            Begin VB.TextBox txtInstEndDt 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   285
               Left            =   8760
               Locked          =   -1  'True
               MaxLength       =   50
               TabIndex        =   41
               Tag             =   "Warranty End Datea3sdf\jkl;a"
               ToolTipText     =   "Maximum Length 50"
               Top             =   2040
               Width           =   1320
            End
            Begin VB.TextBox txtInstStDt 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   285
               Left            =   1680
               MaxLength       =   50
               TabIndex        =   39
               Tag             =   "Warranty Start Date"
               ToolTipText     =   "Maximum Length 50"
               Top             =   2040
               Width           =   1920
            End
            Begin VB.TextBox txtDespatchedFrom 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   285
               Left            =   5040
               MaxLength       =   50
               TabIndex        =   37
               Tag             =   "Despatched From"
               ToolTipText     =   "Maximum Length 50"
               Top             =   1740
               Width           =   1920
            End
            Begin VB.TextBox txtDespatchedDt 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   285
               Left            =   1680
               MaxLength       =   50
               TabIndex        =   36
               Tag             =   "Despatched sOn"
               ToolTipText     =   "Maximum Length 50"
               Top             =   1740
               Width           =   1920
            End
            Begin VB.TextBox txtInvNo 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               ForeColor       =   &H00FF0000&
               Height          =   285
               Left            =   5040
               TabIndex        =   34
               Tag             =   "Invoice No"
               Top             =   1440
               Width           =   1935
            End
            Begin VB.TextBox txtOlsrRefNo 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   285
               Left            =   1680
               MaxLength       =   50
               TabIndex        =   33
               Tag             =   "OLSR Ref No"
               ToolTipText     =   "Maximum Length 50"
               Top             =   1440
               Width           =   1920
            End
            Begin VB.TextBox txtAmcValue 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   285
               Left            =   1680
               MaxLength       =   50
               TabIndex        =   30
               Tag             =   "Approximate AMC Value"
               ToolTipText     =   "Maximum Length 50"
               Top             =   1140
               Width           =   1920
            End
            Begin VB.TextBox txtSalePrice 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   285
               Left            =   8760
               MaxLength       =   50
               TabIndex        =   29
               Tag             =   "Sale Price"
               ToolTipText     =   "Maximum Length 50"
               Top             =   840
               Width           =   2175
            End
            Begin VB.ComboBox cboDollarOrd 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               ForeColor       =   &H00000000&
               Height          =   315
               Left            =   5040
               Style           =   2  'Dropdown List
               TabIndex        =   31
               Tag             =   "Dollar Order"
               Top             =   1125
               Width           =   1935
            End
            Begin VB.CommandButton cmdsubmit 
               Caption         =   "Ok"
               Height          =   255
               Left            =   9960
               Style           =   1  'Graphical
               TabIndex        =   45
               Top             =   2415
               Width           =   975
            End
            Begin VB.TextBox txtAddress 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   8760
               MaxLength       =   200
               TabIndex        =   23
               Tag             =   "Installation Address"
               Top             =   240
               Width           =   2175
            End
            Begin VB.TextBox txtCustArea 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1680
               MaxLength       =   50
               TabIndex        =   21
               Tag             =   "Installation Area"
               ToolTipText     =   "Maximum Length 50"
               Top             =   240
               Width           =   1680
            End
            Begin VB.TextBox txtCustDept 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   5040
               MaxLength       =   50
               TabIndex        =   22
               Tag             =   "Installation Department"
               ToolTipText     =   "Maximum Length 50"
               Top             =   240
               Width           =   1680
            End
            Begin VB.TextBox txtPrdType 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   285
               Left            =   5040
               MaxLength       =   50
               TabIndex        =   25
               Tag             =   "Product Type"
               ToolTipText     =   "Maximum Length 50"
               Top             =   540
               Width           =   1920
            End
            Begin VB.TextBox txtPrdMake 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   285
               Left            =   8760
               MaxLength       =   50
               TabIndex        =   26
               Tag             =   "Product Make"
               ToolTipText     =   "Maximum Length 50"
               Top             =   540
               Width           =   2160
            End
            Begin VB.TextBox txtPrdModel 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   285
               Left            =   1680
               MaxLength       =   50
               TabIndex        =   27
               Tag             =   "Model"
               ToolTipText     =   "Maximum Length 50"
               Top             =   840
               Width           =   1680
            End
            Begin VB.Label Label79 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Host Id"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3720
               TabIndex        =   100
               Top             =   2400
               Width           =   615
            End
            Begin VB.Label Label60 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Inst. Type"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   120
               TabIndex        =   95
               Top             =   2400
               Width           =   870
            End
            Begin VB.Label lblMcNo 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "M/C Number"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   7080
               TabIndex        =   91
               Top             =   1785
               Width           =   1080
            End
            Begin VB.Label Label26 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Config."
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3720
               TabIndex        =   90
               Top             =   885
               Width           =   615
            End
            Begin VB.Label Label46 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "No Of Months"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3720
               TabIndex        =   87
               Top             =   2085
               Width           =   1140
            End
            Begin VB.Label Label45 
               BackStyle       =   0  'Transparent
               Caption         =   "Warr. End Date"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   7080
               TabIndex        =   86
               Top             =   2055
               Width           =   1335
            End
            Begin VB.Label Label44 
               BackStyle       =   0  'Transparent
               Caption         =   "Warr.St. Date"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   120
               TabIndex        =   85
               Top             =   2055
               Width           =   1215
            End
            Begin VB.Label Label43 
               BackStyle       =   0  'Transparent
               Caption         =   "Dispatched Fr."
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   3720
               TabIndex        =   84
               Top             =   1755
               Width           =   1335
            End
            Begin VB.Label Label41 
               BackStyle       =   0  'Transparent
               Caption         =   "Local Purchase"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   7080
               TabIndex        =   83
               Top             =   1455
               Width           =   1335
            End
            Begin VB.Label Label21 
               BackStyle       =   0  'Transparent
               Caption         =   "Despatched On"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   120
               TabIndex        =   82
               Top             =   1755
               Width           =   1335
            End
            Begin VB.Label Label40 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Invoice No"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3720
               TabIndex        =   81
               Top             =   1485
               Width           =   915
            End
            Begin VB.Label Label11 
               BackStyle       =   0  'Transparent
               Caption         =   "On Site or Carry In"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   7080
               TabIndex        =   80
               Top             =   1155
               Width           =   1695
            End
            Begin VB.Label Label10 
               BackStyle       =   0  'Transparent
               Caption         =   "OLSR Ref.No"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   120
               TabIndex        =   79
               Top             =   1455
               Width           =   1215
            End
            Begin VB.Label Label9 
               BackStyle       =   0  'Transparent
               Caption         =   "Approx. AMC Val."
               ForeColor       =   &H00000000&
               Height          =   375
               Left            =   120
               TabIndex        =   78
               Top             =   1155
               Width           =   1575
            End
            Begin VB.Label Label4 
               BackStyle       =   0  'Transparent
               Caption         =   "Sale Price"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   7080
               TabIndex        =   77
               Top             =   855
               Width           =   1215
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Dollar Order"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3720
               TabIndex        =   76
               Top             =   1185
               Width           =   1065
            End
            Begin VB.Label Label14 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Product Cat"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   120
               TabIndex        =   59
               Top             =   585
               Width           =   1005
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Product Model"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   120
               TabIndex        =   58
               Top             =   885
               Width           =   1200
            End
            Begin VB.Label Label13 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Product Type"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3720
               TabIndex        =   57
               Top             =   585
               Width           =   1125
            End
            Begin VB.Label Label16 
               BackStyle       =   0  'Transparent
               Caption         =   "Product Make"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   7080
               TabIndex        =   56
               Top             =   555
               Width           =   1215
            End
            Begin VB.Label lblCustArea 
               BackStyle       =   0  'Transparent
               Caption         =   "Inst. Area"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   120
               TabIndex        =   55
               Top             =   255
               Width           =   855
            End
            Begin VB.Label Label19 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Qty"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   10080
               TabIndex        =   54
               Top             =   2085
               Width           =   300
            End
            Begin VB.Label Label23 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Inst. Address"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   7080
               TabIndex        =   53
               Top             =   285
               Width           =   1140
            End
            Begin VB.Shape Shape7 
               BorderColor     =   &H00008000&
               BorderWidth     =   2
               Height          =   2625
               Left            =   0
               Top             =   120
               Width           =   11055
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
            Begin VB.Image imgHelpCustDept 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   6705
               Stretch         =   -1  'True
               Top             =   240
               Width           =   255
            End
            Begin VB.Label lblCustDept 
               BackStyle       =   0  'Transparent
               Caption         =   "Inst. Dept"
               ForeColor       =   &H00000000&
               Height          =   165
               Left            =   3720
               TabIndex        =   52
               Top             =   300
               Width           =   855
            End
            Begin VB.Image imgHelpPrdModel 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Enabled         =   0   'False
               Height          =   285
               Left            =   3345
               Stretch         =   -1  'True
               Top             =   840
               Width           =   255
            End
         End
         Begin VB.Frame fraEntryDtl 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   2655
            Left            =   -74760
            TabIndex        =   49
            Top             =   3360
            Width           =   11055
            Begin MSFlexGridLib.MSFlexGrid msfEntryDtl 
               Height          =   2295
               Left            =   120
               TabIndex        =   50
               Top             =   240
               Width           =   10815
               _ExtentX        =   19076
               _ExtentY        =   4048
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
               Height          =   2505
               Left            =   0
               Top             =   120
               Width           =   11055
            End
         End
         Begin VB.ComboBox cboPmFrequency 
            Appearance      =   0  'Flat
            Enabled         =   0   'False
            Height          =   315
            Left            =   5160
            Style           =   2  'Dropdown List
            TabIndex        =   18
            Tag             =   "PM Frequency"
            ToolTipText     =   "Select Mode Of Payment"
            Top             =   3600
            Width           =   1695
         End
         Begin MSComCtl2.DTPicker dtpBranchOeDate 
            Height          =   285
            Left            =   5160
            TabIndex        =   15
            Top             =   3270
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   503
            _Version        =   393216
            Enabled         =   0   'False
            Format          =   58851329
            CurrentDate     =   37601
         End
         Begin MSComCtl2.DTPicker dtpDate 
            Height          =   285
            Left            =   5160
            TabIndex        =   11
            Top             =   2700
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   503
            _Version        =   393216
            Enabled         =   0   'False
            Format          =   58851329
            CurrentDate     =   37601
         End
         Begin MSComctlLib.ListView lstCommon 
            Height          =   4695
            Left            =   6960
            TabIndex        =   96
            Top             =   1140
            Width           =   4335
            _ExtentX        =   7646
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
            TabIndex        =   101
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
         Begin VB.Label Label27 
            BackStyle       =   0  'Transparent
            Caption         =   "Com. Date"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   4080
            TabIndex        =   117
            Top             =   4575
            Width           =   975
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Order Value"
            Height          =   195
            Left            =   360
            TabIndex        =   115
            Top             =   4605
            Width           =   1035
         End
         Begin VB.Label Label24 
            BackStyle       =   0  'Transparent
            Caption         =   "Resolution"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   4020
            TabIndex        =   113
            Top             =   4275
            Width           =   975
         End
         Begin VB.Label Label22 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Response Time"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   360
            TabIndex        =   112
            Top             =   4305
            Width           =   1305
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "SLA Remarks"
            Height          =   195
            Left            =   360
            TabIndex        =   109
            Top             =   5160
            Width           =   1155
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            Caption         =   "H.O.Area Name Entry"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   360
            TabIndex        =   107
            Top             =   2460
            Width           =   1845
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            Caption         =   "H.O.Dept/Branch Entry"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   360
            TabIndex        =   106
            Top             =   2160
            Width           =   1965
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "H.O. Customer Entry"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   360
            TabIndex        =   105
            Top             =   1830
            Width           =   1785
         End
         Begin VB.Shape Shape8 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   4515
            Left            =   -74880
            Top             =   1080
            Width           =   11295
         End
         Begin VB.Label Label39 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Branch O.E. No"
            Height          =   195
            Left            =   360
            TabIndex        =   93
            Top             =   3360
            Width           =   1305
         End
         Begin VB.Label Label38 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Date"
            Height          =   195
            Left            =   4020
            TabIndex        =   92
            Top             =   3360
            Width           =   525
         End
         Begin VB.Label lblOrgLoc 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Originating Loc"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   360
            TabIndex        =   89
            Top             =   3990
            Width           =   1275
         End
         Begin VB.Label lblSuppLoc 
            BackStyle       =   0  'Transparent
            Caption         =   "Supp. Loc."
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   4020
            TabIndex        =   88
            Top             =   3960
            Width           =   1095
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Date"
            Height          =   195
            Left            =   4020
            TabIndex        =   75
            Top             =   2760
            Width           =   525
         End
         Begin VB.Label Label42 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "O.E.Date"
            Height          =   195
            Left            =   4020
            TabIndex        =   74
            Top             =   3060
            Width           =   885
         End
         Begin VB.Image imgHelpCustomer 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   5505
            Stretch         =   -1  'True
            Top             =   840
            Width           =   255
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Remarks"
            Height          =   195
            Left            =   360
            TabIndex        =   69
            Top             =   4905
            Width           =   870
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "O.E. No"
            Height          =   195
            Left            =   360
            TabIndex        =   68
            Top             =   3060
            Width           =   645
         End
         Begin VB.Label lblInstNo 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Install No."
            Height          =   195
            Left            =   360
            TabIndex        =   67
            Top             =   2760
            Width           =   870
         End
         Begin VB.Label lblCustName 
            AutoSize        =   -1  'True
            Caption         =   "Customer Name"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   360
            TabIndex        =   66
            Top             =   870
            Width           =   1395
         End
         Begin VB.Shape Shape2 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   5385
            Left            =   120
            Top             =   600
            Width           =   11295
         End
         Begin VB.Label lblDept 
            AutoSize        =   -1  'True
            Caption         =   "Dept. / Branch"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   360
            TabIndex        =   65
            Top             =   1200
            Width           =   1260
         End
         Begin VB.Label lblArea 
            AutoSize        =   -1  'True
            Caption         =   "Area Name"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   360
            TabIndex        =   64
            Top             =   1500
            Width           =   960
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "SLA Type"
            Height          =   195
            Left            =   360
            TabIndex        =   63
            Top             =   3660
            Width           =   810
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
            Left            =   6945
            TabIndex        =   62
            Top             =   825
            Width           =   945
         End
         Begin VB.Shape Shape3 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   5505
            Left            =   -74880
            Top             =   540
            Width           =   11295
         End
         Begin VB.Label Label25 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "P.M. Freq."
            Height          =   195
            Left            =   4020
            TabIndex        =   61
            Top             =   3645
            Width           =   975
         End
      End
      Begin VB.Label lblHeading 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000004&
         Caption         =   "Installation Mapping"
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
         Left            =   4605
         TabIndex        =   73
         Top             =   180
         Width           =   2025
      End
      Begin VB.Label lblReq 
         AutoSize        =   -1  'True
         Caption         =   "Required"
         Height          =   195
         Index           =   0
         Left            =   480
         TabIndex        =   72
         Top             =   6720
         Width           =   765
      End
      Begin VB.Label lblCustomer 
         AutoSize        =   -1  'True
         Caption         =   "Enquiry ID"
         Height          =   195
         Index           =   0
         Left            =   2880
         TabIndex        =   71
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
         TabIndex        =   70
         Top             =   6720
         Width           =   105
      End
      Begin VB.Shape Shape1 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   6945
         Left            =   120
         Top             =   120
         Width           =   11775
      End
   End
   Begin VB.Frame fraPanel 
      BorderStyle     =   0  'None
      Height          =   7335
      Left            =   0
      TabIndex        =   97
      Top             =   0
      Width           =   12015
      Begin VB.CommandButton cmdAction 
         Caption         =   "Map"
         Height          =   255
         Index           =   3
         Left            =   8535
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   480
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Close"
         Height          =   255
         Index           =   5
         Left            =   10485
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   480
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Print"
         Enabled         =   0   'False
         Height          =   255
         Index           =   4
         Left            =   6375
         Style           =   1  'Graphical
         TabIndex        =   5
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
         TabIndex        =   3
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
         TabIndex        =   2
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
         TabIndex        =   1
         Top             =   480
         Width           =   1000
      End
      Begin MSComctlLib.ListView lvwInstallation 
         Height          =   6375
         Left            =   120
         TabIndex        =   98
         Top             =   840
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   11245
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
            Object.Width           =   3528
         EndProperty
         BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   3
            Text            =   "Department"
            Object.Width           =   3528
         EndProperty
         BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   4
            Text            =   "Installation No."
            Object.Width           =   2999
         EndProperty
         BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   5
            Text            =   "Br OE No"
            Object.Width           =   2999
         EndProperty
         BeginProperty ColumnHeader(7) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   6
            Text            =   "Flag"
            Object.Width           =   0
         EndProperty
      End
      Begin VB.Label lblFormHeading 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "INSTALLATION MAPPING"
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   0
         TabIndex        =   99
         Top             =   0
         Width           =   12075
      End
   End
End
Attribute VB_Name = "frmMappedInstall"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Program for Mapping Installation Form
'Programmer    :    Joseph John
'Date Created  :    03-Jan-2003
'Date Completed:    03-Jan-2003

Option Explicit

Dim blnValidateFlag As Boolean
Dim strMode As String
Dim strArrCtrl() As String
Dim strDateFlag As String
Dim strDateDtlFlag As String


Private Sub cmdAction_Click(Index As Integer)
Call doClear(Me)
Call doClearTag
cmdInsert.Enabled = True
SSTInst.Tab = 0
fraCtlDtl.Enabled = False
Select Case Index
       Case 0
            
       Case 1
            If lvwInstallation.SelectedItem Is Nothing Then Exit Sub
            strMode = "MODIFY"
            Call doLoadrecord
            fraInstallation.Visible = True
            
       Case 3
            If lvwInstallation.SelectedItem Is Nothing Then Exit Sub
            strMode = "MAP"
'            cmdInsert.Enabled = False
            If lvwInstallation.SelectedItem.SubItems(6) = "N" Then
               Call doLoadrecord
               Call doEnableText(True)
            End If
            If lvwInstallation.SelectedItem.SubItems(6) = "Y" Then
               Call doLoadPartialRecord
               Call doEnableText(False)
            End If
            fraInstallation.Visible = True
            lvwInstallation.Enabled = True
            
       Case 5
            Unload Me
            Exit Sub
       End Select
       
       lblheading.Caption = strMode
End Sub

Private Function doClearTag()
    lblCustArea.Tag = ""
    lblOrgLoc.Tag = ""
    lblSuppLoc.Tag = ""
    lblOrgLoc.Tag = ""
    lblSuppLoc.Tag = ""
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

Private Function doLoadPartialRecord()

Dim adrsHeader As New ADODB.Recordset
Dim adrsDtls As New ADODB.Recordset
Dim adrsDept As New ADODB.Recordset
Dim adrsSun As New ADODB.Recordset
Dim strConNo As String
Dim strsql As String
Dim iLoop As Integer

    strConNo = lvwInstallation.SelectedItem.SubItems(4)
    lblInstNo.Tag = lvwInstallation.SelectedItem.SubItems(6)
    lstCommon.Enabled = False
    
    strsql = " Select a.n_recordid,a.T_ICNo,a.D_InstallDate,a.T_AreaCode,a.commiteddate," & _
        " a.T_DeptCode,a.T_OENO,a.D_OEDate,a.D_OEDate,a.T_BrOENo,a.D_BrOEDate," & _
        " a.T_OriginatingAName,a.T_SupportingANAme,a.T_orgAreaCode,a.T_supAreaCode,a.T_SLAType," & _
        " a.T_PMFrequency,a.T_Remarks,a.T_SLARemarks,a.T_CustCode,a.T_Custname as HoCust,a.T_AreaName  as HoArea, " & _
        " a.T_DeptName as HoDept,b.T_CustName,c.T_AreaName as CustArea,d.T_DeptName as CustDept FROM tbl_Installation as a, " & _
        " tbl_CustName as b,tbl_CustArea as c, tbl_CustDept as d where T_ICNo = '" & strConNo & "'  AND " & _
        " a.T_CustCode = b.T_CustCode AND a.T_AreaCode=c.T_AreaCode  AND  a.T_DeptCode=d.T_DeptCode"
    
    Call doSqlSelect(strsql, adrsHeader)
      
    strsql = " Select e.T_ICNo,a.N_ICConfigNo,a.n_recordid,a.T_MachineModel,f.T_MachineModelname," & _
             " a.T_Machinenumber, a.T_HostId, a.T_ConfigDetails,a.T_OriginatingAName, " & _
             " a.T_SupportingANAme,a.T_Address,a.N_WarrantyPeriod,a.T_AreaCode,a.T_DeptCode," & _
             " a.D_WarrantyStDate,a.D_WarrantyEndDate,a.T_InsFlag,a.T_OlsrFlag,a.N_Saleprice," & _
             " a.N_AMCValue,a.T_DollarFlag,a.T_OlsrRefNo,a.T_WarrantyType,a.T_LocalPurchase," & _
             " a.T_Despatched,a.T_DespatchedDt,a.T_DespatchedAName,a.T_InvNo,a.T_DeliveredDt," & _
             " a.T_Flag as insFlag,a.t_servicepack,f.t_mtype,f.t_vendorname,f.t_flag  FROM  " & _
             " tbl_installation_oldconfiguration_map as a, tbl_installation_map as e, " & _
             " tbl_installation as d,Tbl_machine_model as f where e.T_ICNo ='" & strConNo & "' " & _
             " And e.n_recordid = d.n_recordid and e.n_recordid = a.n_recordid and   " & _
             " a.n_icconfigno not in(select n_icconfigno from tbl_installation_oldconfiguration " & _
             " where n_recordid = a.n_recordid) and  a.T_MachineModel = f.N_recordid " & _
             " ORDER BY  a.N_ICConfigNo"
      
       
    Call doSqlSelect(strsql, adrsDtls)
    
'    strSql = " Select a.N_ICConfigNo,a.n_recordid,a.T_ServiceType,a.D_WarrantyStDate," & _
             " a.D_WarrantyEndDate,a.N_WarrantyPeriod,b.T_MachineModelname,b.T_Machinenumber, " & _
             " b.T_HostId  FROM Tbl_Installation_Sun_Map as a,Tbl_Installation_OldConfiguration_Map as b, " & _
             " tbl_Installation_Map as c   Where  c.T_ICNo ='" & strConNo & "'  AND " & _
             " c.n_recordid = b.n_recordid AND  a.n_recordid = b.n_recordid AND  " & _
             " a.N_ICConfigNo = b.N_ICConfigNo ORDER BY  a.N_ICConfigNo "
    
    strsql = " Select a.N_srno,a.N_ICConfigNo,a.n_recordid,a.T_ServiceType,a.D_WarrantyStDate," & _
             " a.D_WarrantyEndDate,a.N_WarrantyPeriod,b.T_MachineModel,b.T_Machinenumber, " & _
             " b.T_HostId  FROM Tbl_Installation_Sun_Map as a,Tbl_Installation_OldConfiguration_Map as b, " & _
             " tbl_Installation_Map as c   Where  c.T_ICNo ='" & strConNo & "'  AND " & _
             " c.n_recordid = b.n_recordid AND  a.n_recordid = b.n_recordid AND  " & _
             " a.N_ICConfigNo = b.N_ICConfigNo and a.N_srno not in (select  N_srno " & _
             " FROM Tbl_Installation_Sun Where  n_recordid = b.n_recordid AND  " & _
             " N_ICConfigNo = b.N_ICConfigNo) ORDER BY  a.N_ICConfigNo "
    
    
    Call doSqlSelect(strsql, adrsSun)
    
    If adrsHeader.RecordCount > 0 Then
       adrsHeader.MoveFirst
       
'     .Col = 5
'     .Text = "Product Category"
     
       If adrsHeader("HoCust") <> "" Then txtHoCustomer = adrsHeader("HoCust")
       If adrsHeader("HoDept") <> "" Then txtHoDept = adrsHeader("HoDept")
       If adrsHeader("HoArea") <> "" Then txtHoArea = adrsHeader("HoArea")
       
       If adrsHeader("T_CustName") <> "" Then txtCustomerName = adrsHeader("T_CustName")
       If adrsHeader("CustDept") <> "" Then txtDept = adrsHeader("CustDept")
       If adrsHeader("CustArea") <> "" Then txtArea = adrsHeader("CustArea")
       
       If adrsHeader("T_CustCode") <> "" Then lblCustName.Tag = adrsHeader("T_CustCode")
       If adrsHeader("T_DeptCode") <> "" Then lblDept.Tag = adrsHeader("T_DeptCode")
       If adrsHeader("T_AreaCode") <> "" Then lblArea.Tag = adrsHeader("T_AreaCode")
       If adrsHeader("T_ICNo") <> "" Then txtInstno = adrsHeader("T_ICNo")
       If adrsHeader("D_InstallDate") <> "" Then dtpDate = Format(adrsHeader("D_InstallDate"), glblDateFormat)
       If adrsHeader("T_OENO") <> "" Then txtOeNo = adrsHeader("T_OENO")
       If adrsHeader("D_OEDate") <> "" Then dtpOeDate = Format(adrsHeader("D_OEDate"), glblDateFormat)
       If adrsHeader("T_BrOENo") <> "" Then txtbranchOeNo = adrsHeader("T_BrOENo")
       If adrsHeader("D_BrOEDate") <> "" Then dtpBranchOeDate = Format(adrsHeader("D_BrOEDate"), glblDateFormat)
       If adrsHeader("T_SLAType") <> "" Then
          If adrsHeader("T_SLAType") = "N" Then cboSLAType.ListIndex = 0
          If adrsHeader("T_SLAType") = "S" Then cboSLAType.ListIndex = 1
       End If
'       If adrsHeader("T_Servicetype") <> "" Then cboCustType = adrsHeader("T_Servicetype")
       If adrsHeader("T_Remarks") <> "" Then txtSpecialCommitment = adrsHeader("T_Remarks")
       If adrsHeader("T_PMFrequency") <> "" Then cboPmFrequency = adrsHeader("T_PMFrequency")
       If adrsHeader("T_OriginatingAName") <> "" Then txtOrgLoc = adrsHeader("T_OriginatingAName")
       If adrsHeader("T_SupportingANAme") <> "" Then txtSupLoc = adrsHeader("T_SupportingANAme")
       
       If adrsHeader("T_orgAreaCode") <> "" Then lblOrgLoc.Tag = adrsHeader("T_orgAreaCode")
       If adrsHeader("T_supAreaCode") <> "" Then lblSuppLoc.Tag = adrsHeader("T_supAreaCode")
       If adrsHeader("T_SLARemarks") <> "" Then txtSlaRemarks = adrsHeader("T_SLARemarks")
       If adrsHeader("commiteddate") <> "" Then dtpComDate = adrsHeader("commiteddate")
        
    End If
    
    If adrsDtls.RecordCount > 0 Then
       adrsDtls.MoveFirst
        For iLoop = 1 To adrsDtls.RecordCount
            With msfEntryDtl
                 .Rows = msfEntryDtl.Rows + 1
'                 .TextMatrix(iLoop, 0) = iLoop
                 
                 If adrsDtls("N_ICConfigNo") <> "" Then .TextMatrix(iLoop, 0) = adrsDtls("N_ICConfigNo")
                 If adrsDtls("n_recordid") <> "" Then txtInstno.Tag = adrsDtls("n_recordid")
'                 If adrsDtls("T_AreaName") <> "" Then msfEntryDtl.TextMatrix(iLoop, 2) = adrsDtls("T_AreaName")
'                 If adrsDtls("T_DeptName") <> "" Then msfEntryDtl.TextMatrix(iLoop, 3) = adrsDtls("T_DeptName")
                 If adrsDtls("T_Address") <> "" Then .TextMatrix(iLoop, 4) = adrsDtls("T_Address")
                 
                 If adrsDtls("t_flag") <> "" Then
                    If adrsDtls("t_flag") = "M" Then .TextMatrix(iLoop, 5) = cboProdCat.List(0)
                    If adrsDtls("t_flag") = "P" Then .TextMatrix(iLoop, 5) = cboProdCat.List(1)
                    If adrsDtls("t_flag") = "S" Then .TextMatrix(iLoop, 5) = cboProdCat.List(2)
                    If adrsDtls("t_flag") = "N" Then .TextMatrix(iLoop, 5) = cboProdCat.List(3)
                 End If
                 If adrsDtls("t_mtype") <> "" Then .TextMatrix(iLoop, 6) = adrsDtls("t_mtype")
                 If adrsDtls("t_vendorname") <> "" Then .TextMatrix(iLoop, 7) = adrsDtls("t_vendorname")
                 If adrsDtls("T_MachineModelname") <> "" Then .TextMatrix(iLoop, 8) = adrsDtls("T_MachineModelname")
                 If adrsDtls("T_ConfigDetails") <> "" Then .TextMatrix(iLoop, 9) = adrsDtls("T_ConfigDetails")
                 If adrsDtls("T_MachineNumber") <> "" Then .TextMatrix(iLoop, 10) = adrsDtls("T_MachineNumber")
                 If adrsDtls("T_HostId") <> "" Then .TextMatrix(iLoop, 26) = adrsDtls("T_HostId")
                 
                 If adrsDtls("N_Saleprice") <> "" Then .TextMatrix(iLoop, 11) = adrsDtls("N_Saleprice")
                 If adrsDtls("N_AMCValue") <> "" Then .TextMatrix(iLoop, 12) = adrsDtls("N_AMCValue")
                 
                 If adrsDtls("T_DollarFlag") <> "" Then
                    If adrsDtls("T_DollarFlag") = "Y" Then .TextMatrix(iLoop, 13) = cboDollarOrd.List(0)
                    If adrsDtls("T_DollarFlag") = "N" Then .TextMatrix(iLoop, 13) = cboDollarOrd.List(1)
                 End If
                 
                 If adrsDtls("T_WarrantyType") <> "" Then
                    If adrsDtls("T_WarrantyType") = "ON" Then .TextMatrix(iLoop, 14) = cboCarryIn.List(0)
                    If adrsDtls("T_WarrantyType") = "CA" Then .TextMatrix(iLoop, 14) = cboCarryIn.List(1)
                 End If
                 If adrsDtls("T_OlsrRefNo") <> "" Then .TextMatrix(iLoop, 15) = adrsDtls("T_OlsrRefNo")
                 If adrsDtls("T_InvNo") <> "" Then .TextMatrix(iLoop, 16) = adrsDtls("T_InvNo")
                 If adrsDtls("T_LocalPurchase") <> "" Then
                    If adrsDtls("T_LocalPurchase") = "Y" Then .TextMatrix(iLoop, 17) = cboLocPurchase.List(0)
                    If adrsDtls("T_LocalPurchase") = "N" Then msfEntryDtl.TextMatrix(iLoop, 17) = cboLocPurchase.List(1)
                 End If
                 If adrsDtls("T_DespatchedDt") <> "" Then .TextMatrix(iLoop, 18) = Format(adrsDtls("T_DespatchedDt"), glblDateFormat)
                 If adrsDtls("T_DespatchedAName") <> "" Then .TextMatrix(iLoop, 19) = adrsDtls("T_DespatchedAName")
                 If adrsDtls("D_WarrantyStDate") <> "" Then .TextMatrix(iLoop, 20) = Format(adrsDtls("D_WarrantyStDate"), glblDateFormat)
                 If adrsDtls("N_WarrantyPeriod") <> "" Then .TextMatrix(iLoop, 21) = adrsDtls("N_WarrantyPeriod")
                 If adrsDtls("D_WarrantyEndDate") <> "" Then .TextMatrix(iLoop, 22) = Format(adrsDtls("D_WarrantyEndDate"), glblDateFormat)
                 If adrsDtls("insFlag") <> "" Then
                    If adrsDtls("insFlag") = "I" Then .TextMatrix(iLoop, 23) = cboInstallType.List(0)
                    If adrsDtls("insFlag") = "R" Then .TextMatrix(iLoop, 23) = cboInstallType.List(1)
                    If adrsDtls("insFlag") = "U" Then .TextMatrix(iLoop, 23) = cboInstallType.List(2)
                 End If
'                 If adrsDtls("T_AreaCode") <> "" Then msfEntryDtl.TextMatrix(iLoop, 24) = adrsDtls("T_AreaCode")
'                 If adrsDtls("T_DeptCode") <> "" Then msfEntryDtl.TextMatrix(iLoop, 25) = adrsDtls("T_DeptCode")
                 If adrsDtls("T_machinemodel") <> "" Then .TextMatrix(iLoop, 27) = adrsDtls("T_machinemodel")
                 If adrsDtls("t_servicepack") <> "" Then .TextMatrix(iLoop, 28) = adrsDtls("t_servicepack")
                                  
                                      
                 .Row = iLoop
                 .Col = 1
                 'Set msfEntryDtl.CellPicture = LoadPicture(App.Path & "\PIC\Help.bmp")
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
               If adrsSun("N_srno") <> "" Then .TextMatrix(iLoop, 0) = adrsSun("N_srno")
               If adrsSun("N_ICConfigNo") <> "" Then .TextMatrix(iLoop, 1) = adrsSun("N_ICConfigNo")  ' Sr No Corr First Dtls
               If adrsSun("T_MachineModelname") <> "" Then .TextMatrix(iLoop, 2) = iLoop
               If adrsSun("T_MachineModelname") <> "" Then .TextMatrix(iLoop, 3) = adrsSun("T_MachineModelname")      ' Model
               If adrsSun("T_Machinenumber") <> "" Then .TextMatrix(iLoop, 4) = adrsSun("T_Machinenumber")        ' M/C No
               If adrsSun("T_HostId") <> "" Then .TextMatrix(iLoop, 5) = adrsSun("T_HostId")      ' Host Id
               If adrsSun("T_ServiceType") <> "" Then .TextMatrix(iLoop, 6) = adrsSun("T_ServiceType")  ' Service Type
               If adrsSun("D_WarrantyStDate") <> "" Then .TextMatrix(iLoop, 7) = Format(adrsSun("D_WarrantyStDate"), glblDateFormat) ' Warr St Date
               If adrsSun("N_WarrantyPeriod") <> "" Then .TextMatrix(iLoop, 8) = adrsSun("N_WarrantyPeriod") ' No Of Months
               If adrsSun("D_WarrantyEndDate") <> "" Then .TextMatrix(iLoop, 9) = Format(adrsSun("D_WarrantyEndDate"), glblDateFormat) ' Warr End Date
               adrsSun.MoveNext
            Next iLoop
       End With
    End If

Set adrsHeader = Nothing
Set adrsDtls = Nothing
Set adrsDept = Nothing
Set adrsSun = Nothing


End Function

Private Function doEnableText(blnFlag As Boolean)
    txtCustomerName.Enabled = blnFlag
    txtDept.Enabled = blnFlag
    txtArea.Enabled = blnFlag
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
    lblInstNo.Tag = lvwInstallation.SelectedItem.SubItems(6)
    lstCommon.Enabled = True
    
    strsql = " Select n_recordid,T_ICNo,D_InstallDate,T_AreaCode,T_response,T_resolution," & _
        " T_DeptCode,T_OENO,D_OEDate,D_OEDate,T_BrOENo,D_BrOEDate,T_ICSNo,commiteddate," & _
        " T_OriginatingAName,T_SupportingANAme,T_orgAreaCode,T_supAreaCode,T_SLAType," & _
        " T_PMFrequency,T_Remarks,T_SLARemarks,T_Custname,T_AreaName, " & _
        " T_DeptName FROM tbl_Installation_Map where T_ICNo = '" & strConNo & "'"
    
    Call doSqlSelect(strsql, adrsHeader)
      

    strsql = " Select e.T_ICNo,a.N_ICConfigNo,a.n_recordid,a.T_MachineModel,d.T_MachineModelname,a.T_Machinenumber," & _
        " a.T_HostId,a.T_ConfigDetails,a.T_OriginatingAName,a.T_SupportingANAme,a.T_Address,a.N_WarrantyPeriod, " & _
        " a.T_AreaCode,a.T_DeptCode,a.D_WarrantyStDate,a.D_WarrantyEndDate,a.T_InsFlag," & _
        " a.T_OlsrFlag,a.N_Saleprice,a.N_AMCValue,a.T_DollarFlag,a.T_OlsrRefNo,a.T_WarrantyType," & _
        " a.T_LocalPurchase,a.T_Despatched,a.T_DespatchedDt,a.T_DespatchedAName,a.T_InvNo," & _
        " a.T_DeliveredDt,a.T_Flag as insFlag,a.t_servicepack,d.t_mtype,d.t_vendorname,d.t_flag  FROM   " & _
        " Tbl_Installation_OldConfiguration_Map as a," & _
        " Tbl_machine_model as d,tbl_Installation_Map as e Where e.T_ICNo ='" & strConNo & "'  AND " & _
        " a.n_recordid = e.n_recordid AND a.T_MachineModel = d.n_recordid  " & _
        "  ORDER BY  a.N_ICConfigNo  "
    

    Call doSqlSelect(strsql, adrsDtls)
    
    strsql = " Select a.N_srno,a.N_ICConfigNo,a.n_recordid,a.T_ServiceType,a.D_WarrantyStDate," & _
             " a.D_WarrantyEndDate,a.N_WarrantyPeriod,d.T_MachineModelname,b.T_Machinenumber, " & _
             " b.T_HostId  FROM Tbl_Installation_Sun_Map as a,Tbl_Installation_OldConfiguration_Map as b, " & _
             " tbl_Installation_Map as c,Tbl_machine_model as d   Where  c.T_ICNo ='" & strConNo & "'  AND " & _
             " c.n_recordid = b.n_recordid AND  a.n_recordid = b.n_recordid AND  " & _
             " a.N_ICConfigNo = b.N_ICConfigNo And b.T_MachineModel = d.n_recordid  ORDER BY  a.N_ICConfigNo "
    
    Call doSqlSelect(strsql, adrsSun)
    
    If adrsHeader.RecordCount > 0 Then
       adrsHeader.MoveFirst
       
'     .Col = 5
'     .Text = "Product Category"
     
       If adrsHeader("T_CustName") <> "" Then txtHoCustomer = adrsHeader("T_CustName")
       If adrsHeader("T_DeptName") <> "" Then txtHoDept = adrsHeader("T_DeptName")
       If adrsHeader("T_AreaName") <> "" Then txtHoArea = adrsHeader("T_AreaName")
'       If adrsHeader("T_CustCode") <> "" Then lblCustName.Tag = adrsHeader("T_CustCode")
'       If adrsHeader("T_DeptCode") <> "" Then lblDept.Tag = adrsHeader("T_DeptCode")
'       If adrsHeader("T_AreaCode") <> "" Then lblArea.Tag = adrsHeader("T_AreaCode")
       If adrsHeader("T_ICNo") <> "" Then txtInstno = adrsHeader("T_ICNo")
       If adrsHeader("D_InstallDate") <> "" Then dtpDate = Format(adrsHeader("D_InstallDate"), glblDateFormat)
       If adrsHeader("T_OENO") <> "" Then txtOeNo = adrsHeader("T_OENO")
       If adrsHeader("D_OEDate") <> "" Then dtpOeDate = Format(adrsHeader("D_OEDate"), glblDateFormat)
       If adrsHeader("T_BrOENo") <> "" Then txtbranchOeNo = adrsHeader("T_BrOENo")
       If adrsHeader("D_BrOEDate") <> "" Then dtpBranchOeDate = Format(adrsHeader("D_BrOEDate"), glblDateFormat)
       If adrsHeader("T_SLAType") <> "" Then
          If adrsHeader("T_SLAType") = "N" Then cboSLAType.ListIndex = 0
          If adrsHeader("T_SLAType") = "S" Then cboSLAType.ListIndex = 1
       End If
'       If adrsHeader("T_Servicetype") <> "" Then cboCustType = adrsHeader("T_Servicetype")
       If adrsHeader("T_Remarks") <> "" Then txtSpecialCommitment = adrsHeader("T_Remarks")
       If adrsHeader("T_PMFrequency") <> "" Then cboPmFrequency = adrsHeader("T_PMFrequency")
       If adrsHeader("T_OriginatingAName") <> "" Then txtOrgLoc = adrsHeader("T_OriginatingAName")
       If adrsHeader("T_SupportingANAme") <> "" Then txtSupLoc = adrsHeader("T_SupportingANAme")
       
       If adrsHeader("T_orgAreaCode") <> "" Then lblOrgLoc.Tag = adrsHeader("T_orgAreaCode")
       If adrsHeader("T_supAreaCode") <> "" Then lblSuppLoc.Tag = adrsHeader("T_supAreaCode")
       If adrsHeader("T_SLARemarks") <> "" Then txtSlaRemarks = adrsHeader("T_SLARemarks")
       If adrsHeader("T_ICSNo") <> "" Then txtOrder = adrsHeader("T_ICSNo")
       If adrsHeader("T_response") <> "" Then txtResponse = adrsHeader("T_response")
       If adrsHeader("T_resolution") <> "" Then txtResolution = adrsHeader("T_resolution")
       If adrsHeader("commiteddate") <> "" Then dtpComDate = adrsHeader("commiteddate")
       
    
    End If
    
    If adrsDtls.RecordCount > 0 Then
       adrsDtls.MoveFirst
        For iLoop = 1 To adrsDtls.RecordCount
            With msfEntryDtl
                 .Rows = msfEntryDtl.Rows + 1
'                 .TextMatrix(iLoop, 0) = iLoop
                 
                 If adrsDtls("N_ICConfigNo") <> "" Then msfEntryDtl.TextMatrix(iLoop, 0) = adrsDtls("N_ICConfigNo")
                 If adrsDtls("n_recordid") <> "" Then txtInstno.Tag = adrsDtls("n_recordid")
'                 If adrsDtls("T_AreaName") <> "" Then msfEntryDtl.TextMatrix(iLoop, 2) = adrsDtls("T_AreaName")
'                 If adrsDtls("T_DeptName") <> "" Then msfEntryDtl.TextMatrix(iLoop, 3) = adrsDtls("T_DeptName")
                 If adrsDtls("T_Address") <> "" Then msfEntryDtl.TextMatrix(iLoop, 4) = adrsDtls("T_Address")
                 
                 If adrsDtls("t_flag") <> "" Then
                    If adrsDtls("t_flag") = "M" Then msfEntryDtl.TextMatrix(iLoop, 5) = cboProdCat.List(0)
                    If adrsDtls("t_flag") = "P" Then msfEntryDtl.TextMatrix(iLoop, 5) = cboProdCat.List(1)
                    If adrsDtls("t_flag") = "S" Then msfEntryDtl.TextMatrix(iLoop, 5) = cboProdCat.List(2)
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
                    If adrsDtls("T_DollarFlag") = "Y" Then msfEntryDtl.TextMatrix(iLoop, 13) = cboDollarOrd.List(0)
                    If adrsDtls("T_DollarFlag") = "N" Then msfEntryDtl.TextMatrix(iLoop, 13) = cboDollarOrd.List(1)
                 End If
                 
                 If adrsDtls("T_WarrantyType") <> "" Then
                    If adrsDtls("T_WarrantyType") = "ON" Then msfEntryDtl.TextMatrix(iLoop, 14) = cboCarryIn.List(0)
                    If adrsDtls("T_WarrantyType") = "CA" Then msfEntryDtl.TextMatrix(iLoop, 14) = cboCarryIn.List(1)
                 End If
                 If adrsDtls("T_OlsrRefNo") <> "" Then msfEntryDtl.TextMatrix(iLoop, 15) = adrsDtls("T_OlsrRefNo")
                 If adrsDtls("T_InvNo") <> "" Then msfEntryDtl.TextMatrix(iLoop, 16) = adrsDtls("T_InvNo")
                 If adrsDtls("T_LocalPurchase") <> "" Then
                    If adrsDtls("T_LocalPurchase") = "Y" Then msfEntryDtl.TextMatrix(iLoop, 17) = cboLocPurchase.List(0)
                    If adrsDtls("T_LocalPurchase") = "N" Then msfEntryDtl.TextMatrix(iLoop, 17) = cboLocPurchase.List(1)
                 End If
                 If adrsDtls("T_DespatchedDt") <> "" Then msfEntryDtl.TextMatrix(iLoop, 18) = Format(adrsDtls("T_DespatchedDt"), glblDateFormat)
                 If adrsDtls("T_DespatchedAName") <> "" Then msfEntryDtl.TextMatrix(iLoop, 19) = adrsDtls("T_DespatchedAName")
                 If adrsDtls("D_WarrantyStDate") <> "" Then msfEntryDtl.TextMatrix(iLoop, 20) = Format(adrsDtls("D_WarrantyStDate"), glblDateFormat)
                 If adrsDtls("N_WarrantyPeriod") <> "" Then msfEntryDtl.TextMatrix(iLoop, 21) = adrsDtls("N_WarrantyPeriod")
                 If adrsDtls("D_WarrantyEndDate") <> "" Then msfEntryDtl.TextMatrix(iLoop, 22) = Format(adrsDtls("D_WarrantyEndDate"), glblDateFormat)
                 If adrsDtls("insFlag") <> "" Then
                    If adrsDtls("insFlag") = "I" Then msfEntryDtl.TextMatrix(iLoop, 23) = cboInstallType.List(0)
                    If adrsDtls("insFlag") = "R" Then msfEntryDtl.TextMatrix(iLoop, 23) = cboInstallType.List(1)
                    If adrsDtls("insFlag") = "U" Then msfEntryDtl.TextMatrix(iLoop, 23) = cboInstallType.List(2)
                 End If
'                 If adrsDtls("T_AreaCode") <> "" Then msfEntryDtl.TextMatrix(iLoop, 24) = adrsDtls("T_AreaCode")
'                 If adrsDtls("T_DeptCode") <> "" Then msfEntryDtl.TextMatrix(iLoop, 25) = adrsDtls("T_DeptCode")
                    
                 If adrsDtls("T_MachineModel") <> "" Then msfEntryDtl.TextMatrix(iLoop, 27) = adrsDtls("T_MachineModel")
                 If adrsDtls("t_servicepack") <> "" Then msfEntryDtl.TextMatrix(iLoop, 28) = adrsDtls("t_servicepack")
                 
                                      
                 .Row = iLoop
                 .Col = 1
                 'Set msfEntryDtl.CellPicture = LoadPicture(App.Path & "\PIC\Help.bmp")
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
               If adrsSun("N_srno") <> "" Then .TextMatrix(iLoop, 0) = adrsSun("N_srno")
               If adrsSun("N_ICConfigNo") <> "" Then .TextMatrix(iLoop, 1) = adrsSun("N_ICConfigNo")  ' Sr No Corr First Dtls
               If adrsSun("T_MachineModelname") <> "" Then .TextMatrix(iLoop, 2) = iLoop
               If adrsSun("T_MachineModelname") <> "" Then .TextMatrix(iLoop, 3) = adrsSun("T_MachineModelname")      ' Model
               If adrsSun("T_Machinenumber") <> "" Then .TextMatrix(iLoop, 4) = adrsSun("T_Machinenumber")        ' M/C No
               If adrsSun("T_HostId") <> "" Then .TextMatrix(iLoop, 5) = adrsSun("T_HostId")      ' Host Id
               If adrsSun("T_ServiceType") <> "" Then .TextMatrix(iLoop, 6) = adrsSun("T_ServiceType")  ' Service Type
               If adrsSun("D_WarrantyStDate") <> "" Then .TextMatrix(iLoop, 7) = Format(adrsSun("D_WarrantyStDate"), glblDateFormat) ' Warr St Date
               If adrsSun("N_WarrantyPeriod") <> "" Then .TextMatrix(iLoop, 8) = adrsSun("N_WarrantyPeriod") ' No Of Months
               If adrsSun("D_WarrantyEndDate") <> "" Then .TextMatrix(iLoop, 9) = Format(adrsSun("D_WarrantyEndDate"), glblDateFormat) ' Warr End Date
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



Private Function doClearDtlCntrls()
'    txtCstArea = ""
'    txtCstArea = ""
'    txtPrdMdl = ""
'    txtChangeAmcValue = ""
'    txtChangeOlsrRefNo = ""
'    txtDespatchedOn = ""
'    txtWarrStDate = ""
'    cboInst.ListIndex = -1
'    txtCstDept = ""
'    txtprdtyp = ""
'    txtConfiguration = ""
'    cboChangeDollarOrder.ListIndex = -1
'    txtInvoiceNo = ""
'    txtDespatchedLoc = ""
'    txtMonths = ""
'    txtInstAddress = ""
'    txtPrdMak = ""
'    txtChangeSalePrice = ""
'    cboChangeCarryIn.ListIndex = -1
'    cboLocalPurchase.ListIndex = -1
'    txtMachineNumber = ""
'    txtWarrantyEndDt = ""
'    txtQuantity = ""

End Function

Private Function doModifyFlex()
Dim iLoop As Integer

    With msfEntryDtl
         iLoop = .Row
'         .TextMatrix(iLoop, 2) = txtCustArea
'         .TextMatrix(iLoop, 3) = txtCustDept
'         .TextMatrix(iLoop, 4) = txtAddress
'         .TextMatrix(iLoop, 5) = cboProdDtlCat
'         .TextMatrix(iLoop, 6) = txtprdtyp
'         .TextMatrix(iLoop, 7) = txtPrdMak
'         .TextMatrix(iLoop, 8) = txtPrdMdl
'         .TextMatrix(iLoop, 9) = txtConfiguration
'         .TextMatrix(iLoop, 10) = txtMachineNumber
'         .TextMatrix(iLoop, 11) = txtChangeSalePrice
'         .TextMatrix(iLoop, 12) = txtChangeAmcValue
'         .TextMatrix(iLoop, 13) = cboChangeDollarOrder
'         .TextMatrix(iLoop, 14) = cboChangeCarryIn
'         .TextMatrix(iLoop, 15) = txtChangeOlsrRefNo
'         .TextMatrix(iLoop, 16) = txtInvoiceNo
'         .TextMatrix(iLoop, 17) = cboLocalPurchase
'         .TextMatrix(iLoop, 18) = txtDespatchedOn
'         .TextMatrix(iLoop, 19) = txtDespatchedLoc
'
'         .TextMatrix(iLoop, 20) = txtWarrStDate
'         .TextMatrix(iLoop, 21) = txtMonths
'         .TextMatrix(iLoop, 22) = txtWarrantyEndDt
'         .TextMatrix(iLoop, 23) = cboInst
'
'         .TextMatrix(iLoop, 24) = lblCstArea.Tag
'         .TextMatrix(iLoop, 25) = lblCstDept.Tag
         
    End With
End Function


Private Sub cmdInsert_Click()
    Call dofrmPosition(frmNewCustomer, "MN103")
End Sub

Private Sub cmdok_Click()
Dim iLoop As Integer
Dim jLoop As Integer

    If getformValidate(Me, txtCustomerName) = False Then
       SSTInst.Tab = 0
       Exit Sub
    End If
        
    For iLoop = 1 To msfEntryDtl.Rows - 1
        If msfEntryDtl.TextMatrix(iLoop, 2) = "" And UCase(lblSuppLoc.Tag) = UCase(udtsourceInfo.strSourceID) Then
           Call doMsgDisplay("ASSL9999", "Enter The Installation Area Of Record " & iLoop)
           SSTInst.Tab = 1
           Exit Sub
        End If
    Next iLoop
    
    If strMode = "MAP" Then
       If doDbInsert = True Then
          Call doExecuteQry
          Call doMsgDisplay("ASSL2015", "Mapped")
       Else
          Exit Sub
       End If
    End If

    fraInstallation.Visible = False
    msfEntryDtl.Rows = 1
    msfSundtls.Rows = 1
'    lvwInstallation.ListItems.Clear
'    If strMode = "VIEW" Then Call doUnlockme

End Sub

Private Function doDbInsert() As Boolean
Dim iLoop As Integer
Dim strsql As String
Dim strSlaType As String
Dim strOlsrFlag As String
Dim strDesFlag As String
Dim strPendFlag As String

    If cboSLAType.ListIndex = 0 Then strSlaType = "N"
    If cboSLAType.ListIndex = 1 Then strSlaType = "S"
        
    If txtOrgLoc = txtSupLoc Then strOlsrFlag = "1"
    If txtOrgLoc <> txtSupLoc Then strOlsrFlag = "2"
    
    On Error GoTo ERR_HANDLER
    adcnDb.BeginTrans
    
'    If strMode = "INSERT" Then
'
'
'       strSql = " Delete From Tbl_installation_OldConfiguration Where n_recordid =" & Val(txtInstno.Tag) & ""
'       Call doSqlDelete(strSql)
'
'       strSql = " Delete From Tbl_installation Where n_recordid =" & Val(txtInstno.Tag) & ""
'       Call doSqlDelete(strSql)
'
'       strSql = " Delete From tbl_Installation_Sun Where n_recordid =" & Val(txtInstno.Tag) & ""
'       Call doSqlDelete(strSql)
'
'    End If
   If lblInstNo.Tag = "N" Then
      strsql = " Insert InTo Tbl_installation (N_recordid,T_ICNo,D_InstallDate,T_CustCode, " & _
            " T_AreaCode,T_DeptCode,T_Custname,T_AreaName,T_DeptName,T_OriginatingAName, " & _
            " T_SupportingANAme,T_orgAreaCode,T_supAreaCode,T_OENO,D_OEDate,T_BrOENo, " & _
            " D_BrOEDate,T_SLAType,T_PMFrequency,T_Remarks,T_SLARemarks," & _
            " T_sourceid,T_year,D_updateddate,T_ICSNo,T_response,T_resolution,commiteddate ) Values  ( " & Val(txtInstno.Tag) & ", " & _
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
            " '" & udtsourceInfo.strSourceID & "','" & Year(glblServerDate) & "', " & _
            " " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & "," & _
            " " & Val(txtOrder) & "," & Val(txtResponse) & ", " & Val(txtResolution) & "," & _
            " " & glblDateConnect & Format(dtpComDate, glblDateFormat) & glblDateConnect & " )"


      If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER
    ElseIf lblInstNo.Tag = "Y" Then
      strsql = " Update Tbl_installation set D_updateddate = " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " Where T_ICNo = '" & Trim(txtInstno) & "'"
      If doSqlUpdate(strsql) = False Then GoTo ERR_HANDLER
    End If
    
    For iLoop = 1 To msfEntryDtl.Rows - 1
        If msfEntryDtl.TextMatrix(iLoop, 18) <> "" Then
           strDesFlag = "Y"
           strPendFlag = "C"
        ElseIf msfEntryDtl.TextMatrix(iLoop, 18) = "" Then
           strDesFlag = "N"
           strPendFlag = "P"
        End If
        strsql = " Insert InTo Tbl_installation_OldConfiguration (N_ICConfigNo,n_recordid," & _
                 " T_machinemodel,T_MachineNumber,T_OriginatingAName,T_SupportingANAme," & _
                 " T_Address,T_AreaCode,T_DeptCode," & _
                 " N_WarrantyPeriod,T_InsFlag,T_ConfigDetails,T_OlsrFlag,T_conflag," & _
                 " N_Saleprice,N_AMCValue,T_DollarFlag,T_OlsrRefNo,T_WarrantyType," & _
                 " T_LocalPurchase,T_Despatched ,T_DespatchedAName,T_InvNo," & _
                 " T_sourceid,T_year,T_Flag,T_HostId  "

        If msfEntryDtl.TextMatrix(iLoop, 20) <> "" Then strsql = strsql & " ,D_WarrantyStDate"
        If msfEntryDtl.TextMatrix(iLoop, 22) <> "" Then strsql = strsql & " ,D_WarrantyEndDate"
        If msfEntryDtl.TextMatrix(iLoop, 18) <> "" Then strsql = strsql & " ,T_DespatchedDt"
        
        strsql = strsql & " ,t_servicepack) VALUES (" & msfEntryDtl.TextMatrix(iLoop, 0) & "," & Val(txtInstno.Tag) & "," & _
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
                 " '" & msfEntryDtl.TextMatrix(iLoop, 26) & "' "
        If msfEntryDtl.TextMatrix(iLoop, 20) <> "" Then strsql = strsql & " ," & glblDateConnect & Format(msfEntryDtl.TextMatrix(iLoop, 20), glblDateFormat) & glblDateConnect & " "
        If msfEntryDtl.TextMatrix(iLoop, 22) <> "" Then strsql = strsql & " ," & glblDateConnect & Format(msfEntryDtl.TextMatrix(iLoop, 22), glblDateFormat) & glblDateConnect & " "
        If msfEntryDtl.TextMatrix(iLoop, 18) <> "" Then strsql = strsql & " ," & glblDateConnect & Format(msfEntryDtl.TextMatrix(iLoop, 18), glblDateFormat) & glblDateConnect & " "
        strsql = strsql & ",' ' & '" & msfEntryDtl.TextMatrix(iLoop, 28) & "' )"
        
        If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER
        
    Next iLoop
        
    If msfSundtls.Rows > 1 Then
       For iLoop = 1 To msfSundtls.Rows - 1
           strsql = " Insert InTo tbl_Installation_Sun (N_srno,N_ICConfigNo,n_recordid," & _
                    " T_ServiceType,D_WarrantyStDate,D_WarrantyEndDate,N_WarrantyPeriod)" & _
                    " VALUES  (" & iLoop & "," & msfSundtls.TextMatrix(iLoop, 1) & ", " & _
                    " " & Val(txtInstno.Tag) & ",'" & msfSundtls.TextMatrix(iLoop, 6) & "'," & _
                    " " & glblDateConnect & Format(msfSundtls.TextMatrix(iLoop, 7), glblDateFormat) & glblDateConnect & " ," & _
                    " " & glblDateConnect & Format(msfSundtls.TextMatrix(iLoop, 9), glblDateFormat) & glblDateConnect & " ," & _
                    " " & msfSundtls.TextMatrix(iLoop, 8) & ") "
           If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER
       Next iLoop
    End If
    
    strsql = " Delete From Tbl_installation_OldConfiguration_Map Where n_recordid =" & Val(txtInstno.Tag) & ""
    Call doSqlDelete(strsql)

    strsql = " Delete From Tbl_installation_Map Where n_recordid =" & Val(txtInstno.Tag) & ""
    Call doSqlDelete(strsql)

    strsql = " Delete From tbl_Installation_Sun_Map Where n_recordid =" & Val(txtInstno.Tag) & ""
    Call doSqlDelete(strsql)

    adcnDb.CommitTrans
    doDbInsert = True
    Exit Function
    
ERR_HANDLER:
    adcnDb.RollbackTrans
    Call doMsgDisplay("ASSL2016")
    doDbInsert = False
End Function

Private Sub cmdsubmit_Click()
    
    If Trim(txtCustArea) = "" And lblSuppLoc.Tag = udtsourceInfo.strSourceID Then
       Call doMsgDisplay("ASSL9999", "Enter The Installation Area ")
       SSTInst.Tab = 1
       Exit Sub
    End If
    
    If getformValidate(Me, txtCustArea, txtAddress, cboProdCat, txtPrdType, txtPrdMake, txtPrdModel, txtAmcValue, cboDollarOrd, cboCarryIn) = False Then Exit Sub
        
    Call doAddFlexGrid(lblMcNo.Tag)
    Call doClearControl
    fraCtlDtl.Enabled = False
End Sub

Private Function doClearControl()
    txtCustArea = ""
    cboProdCat.ListIndex = -1
    txtPrdModel = ""
    txtAmcValue = ""
    txtOlsrRefNo = ""
    txtDespatchedDt = ""
    txtInstStDt = ""
    cboInstallType.ListIndex = -1
    txtCustDept = ""
    txtPrdType = ""
    txtConfig = ""
    cboDollarOrd.ListIndex = -1
    txtInvNo = ""
    txtDespatchedFrom = ""
    txtmths = ""
    txtAddress = ""
    txtPrdMake = ""
    txtSalePrice = ""
    cboCarryIn.ListIndex = -1
    cboLocPurchase.ListIndex = -1
    txtMcNumber = ""
    txtInstEndDt = ""
    txtQty = ""
End Function

Private Function doAddFlexGrid(iLoop As Integer)

    With msfEntryDtl
'         .Rows = msfEntryDtl.Rows + 1
'         .TextMatrix(iLoop, 0) = iLoop
         .TextMatrix(iLoop, 1) = "" ' Config no( Conversion No)
         .TextMatrix(iLoop, 2) = txtCustArea
         .TextMatrix(iLoop, 3) = txtCustDept
         .TextMatrix(iLoop, 4) = txtAddress
         .TextMatrix(iLoop, 5) = cboProdCat
         .TextMatrix(iLoop, 6) = txtPrdType
         .TextMatrix(iLoop, 7) = txtPrdMake
         .TextMatrix(iLoop, 8) = txtPrdModel
         .TextMatrix(iLoop, 9) = txtConfig
         .TextMatrix(iLoop, 10) = txtMcNumber
         .TextMatrix(iLoop, 11) = txtSalePrice
         .TextMatrix(iLoop, 12) = txtAmcValue
         .TextMatrix(iLoop, 13) = cboDollarOrd
         .TextMatrix(iLoop, 14) = cboCarryIn
         .TextMatrix(iLoop, 15) = txtOlsrRefNo
         .TextMatrix(iLoop, 16) = txtInvNo
         .TextMatrix(iLoop, 17) = cboLocPurchase
         .TextMatrix(iLoop, 18) = txtDespatchedDt
         .TextMatrix(iLoop, 19) = txtDespatchedFrom
         
         .TextMatrix(iLoop, 20) = txtInstStDt
         .TextMatrix(iLoop, 21) = txtmths
         .TextMatrix(iLoop, 22) = txtInstEndDt
         .TextMatrix(iLoop, 23) = cboInstallType
         .TextMatrix(iLoop, 24) = lblCustArea.Tag
         .TextMatrix(iLoop, 25) = lblCustDept.Tag
         .TextMatrix(iLoop, 26) = txtHostId

    End With

End Function


Private Function doAssignSunFlexDtls()
Dim iLoop As Integer
    With msfEntryDtl
         iLoop = .Row
         
'         .TextMatrix(iLoop, 2) = txtInsArea
'         .TextMatrix(iLoop, 3) = txtInsDept
'         .TextMatrix(iLoop, 4) = txtInsAdd
'         .TextMatrix(iLoop, 10) = txtSunMcNo
'         .TextMatrix(iLoop, 11) = txtSunSalePrice
'         .TextMatrix(iLoop, 12) = txtSunAMCValue
'         .TextMatrix(iLoop, 15) = txtSunOlsrRefNo
'         .TextMatrix(iLoop, 16) = txtSunInvNo
'
'         .TextMatrix(iLoop, 18) = txtSunDespOn
'         .TextMatrix(iLoop, 19) = txtSunDespLoc
'         .TextMatrix(iLoop, 20) = txtSunWarrStDate
'         .TextMatrix(iLoop, 21) = txtSunMonths
'         .TextMatrix(iLoop, 22) = txtSunWarrantyEndDate
'         .TextMatrix(iLoop, 26) = txtSunHostId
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

Private Sub doAssignSunFlex()

Dim introw As Integer
Dim intMax As Integer
Dim iLoop As Integer

'introw = msfSundtls.Rows
'intMax = introw + txtSunSrNo.Count


With msfSundtls
'     For iLoop = introw To intMax - 1
'        .Rows = .Rows + 1
'        .TextMatrix(iLoop, 1) = txtProductCat.Tag  ' Sr No Corr First Dtls
'        .TextMatrix(iLoop, 2) = iLoop
'        .TextMatrix(iLoop, 3) = txtProdModel       ' Model
'        .TextMatrix(iLoop, 4) = txtSunMcNo         ' M/C No
'        .TextMatrix(iLoop, 5) = txtSunHostId       ' Host Id
'        .TextMatrix(iLoop, 6) = txtServType(iLoop - introw) ' Service Type
'        .TextMatrix(iLoop, 7) = Format(txtWarrStDtlDate(iLoop - introw), glblDateFormat) ' Warr St Date
'        .TextMatrix(iLoop, 8) = txtNoOfMonths(iLoop - introw) ' No Of Months
'        .TextMatrix(iLoop, 9) = Format(txtWarrEndDate(iLoop - introw), glblDateFormat) ' Warr End Date
'     Next iLoop
End With

End Sub

Private Sub Form_Load()
    Call doFormSettings(Me)
    Call doLoadList
'    Call doInitializeCntrl
    Call doGridEntrySet
    Call doGridSunDtl
    Call doExecuteQry
    fraInstallation.Visible = False
End Sub

Private Function doExecuteQry()
Dim adrsMap As New ADODB.Recordset
Dim lstItmAdd As ListItem
Dim strRecordId As String
Dim strsql As String
    strsql = " Select N_recordid,T_Custname,T_AreaName,T_DeptName,T_ICNo,D_InstallDate,T_BrOENo,'N' as Flag  " & _
             " From tbl_Installation_Map where T_ICNo not in (select T_ICNo from " & _
             " Tbl_installation) "
    strsql = strsql & " UNION "
            
    strsql = strsql & " Select a.N_recordid,a.T_Custname,a.T_AreaName,a.T_DeptName,a.T_ICNo,a.D_InstallDate,a.T_BrOENo,'Y' as Flag  " & _
             " from tbl_installation_oldconfiguration_map as b, tbl_installation_map as a," & _
             " tbl_installation_oldconfiguration as c, tbl_installation as d where " & _
             " a.n_recordid = d.n_recordid and  a.n_recordid = b.n_recordid and " & _
             " b.n_recordid = c.n_recordid and b.n_icconfigno not in(select n_icconfigno  " & _
             " from tbl_installation_oldconfiguration where n_recordid = b.n_recordid)"

    Call doSqlSelect(strsql, adrsMap)
    lvwInstallation.ListItems.Clear
    If adrsMap.RecordCount > 0 Then
       adrsMap.MoveFirst
        With lvwInstallation
             If adrsMap.RecordCount > 0 Then
                adrsMap.MoveFirst
                While Not adrsMap.EOF
                      Set lstItmAdd = .ListItems.Add(, , adrsMap.AbsolutePosition)
                      If Not IsNull(adrsMap("T_CustName")) Then lstItmAdd.SubItems(1) = adrsMap("T_CustName")
                      If Not IsNull(adrsMap("T_AreaName")) Then lstItmAdd.SubItems(2) = adrsMap("T_AreaName")
                      If Not IsNull(adrsMap("T_DeptName")) Then lstItmAdd.SubItems(3) = adrsMap("T_DeptName")
                      
                      If Not IsNull(adrsMap("T_ICNo")) Then lstItmAdd.SubItems(4) = adrsMap("T_ICNo")
                      If Not IsNull(adrsMap("T_BrOENo")) Then lstItmAdd.SubItems(5) = Format(adrsMap("T_BrOENo"), glblDateFormat)
                      
                      If Not IsNull(adrsMap("Flag")) Then lstItmAdd.SubItems(6) = adrsMap("Flag")
                                            
                                            
                      strRecordId = strRecordId & "," & adrsMap("N_recordid")
                      adrsMap.MoveNext
                Wend
             Else
                    Set adrsMap = Nothing
             End If
             Set lstItmAdd = Nothing
        End With
        
        strRecordId = Mid(strRecordId, 2)
        If strRecordId <> "" Then
           strsql = " Delete From Tbl_installation_OldConfiguration_Map Where n_recordid not in (" & strRecordId & ")"
           Call doSqlDelete(strsql)
        
           strsql = " Delete From Tbl_installation_Map Where n_recordid not in (" & strRecordId & ")"
           Call doSqlDelete(strsql)
        
           strsql = " Delete From tbl_Installation_Sun_Map Where n_recordid not in (" & strRecordId & ")"
           Call doSqlDelete(strsql)
        End If
        Set lstItmAdd = Nothing
    Else
   '    Call doMsgDisplay("ASSL2007")
    End If
    Set adrsMap = Nothing
        
End Function


Private Function doLoadList()
Dim adrsSerType As New ADODB.Recordset
Dim adrsFrequency As New ADODB.Recordset
Dim strsql As String
    
    strsql = "Select T_PMFrequency,N_recordid From tbl_PMFrequency Order By N_recordid "
    Call doSqlSelect(strsql, adrsFrequency)


    Call doDataListAdd(adrsFrequency, cboPmFrequency, "T_PMFrequency")
    Call doUserListadd(cboSLAType, "Std Agreement", "24X7 Agreement")
    Call doUserListadd(cboProdCat, "Machine", "Peripheral", "Software", "Network")
'    Call doUserListadd(cboProdDtlCat, "Machine", "Peripheral", "Software")
    Call doUserListadd(cboInstallType, "Installation", "Rental", "Upgradation")
'    Call doUserListadd(cboInst, "Installation", "Rental", "Upgradation")
    Call doUserListadd(cboCarryIn, "On Site", "Carry-In")
'    Call doUserListadd(cboChangeCarryIn, "On Site", "Carry-In")
    Call doUserListadd(cboLocPurchase, "Yes", "No")
'    Call doUserListadd(cboLocalPurchase, "Yes", "No")
    Call doUserListadd(cboDollarOrd, "Yes", "No")
'    Call doUserListadd(cboChangeDollarOrder, "Yes", "No")
'    For iLoop = 2 To 24 Step 2
'        cboResponse.AddItem iLoop
'        cboResponse.ListIndex = jLoop
'        cboResponse.ItemData(jLoop) = jLoop + 1
'        jLoop = jLoop + 1
'    Next iLoop
'    cboResponse.ListIndex = -1
'    jLoop = 0
'
'    For iLoop = 2 To 72 Step 2
'        cboResolution.AddItem iLoop
'        cboResolution.ListIndex = jLoop
'        cboResolution.ItemData(jLoop) = jLoop + 1
'        jLoop = jLoop + 1
'    Next iLoop
'    cboResolution.ListIndex = -1
    
'    cboCustType.ListIndex = 0
    cboSLAType.ListIndex = 0
    cboSLAType.ListIndex = 0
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
    strsql = " Select T_AreaName,T_AreaCode FROM tbl_CustArea Order By T_AreaName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Area List", Replace(Trim(txtName), "'", "''"), blnFlag)
    txtName.Text = strSelName
    If txtName.Name = "txtCustArea" Then lblCustArea.Tag = strSelCode
'       txtAddress = strSelName
'    End If
'    If txtName.Name = "txtInsArea" Then lblInsArea.Tag = strSelCode
    
'    If txtName.Name = "txtCstArea" Then lblCstArea.Tag = strSelCode
    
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
'    If txtName.Name = "txtCstDept" Then lblCstDept.Tag = strSelCode
'    If txtName.Name = "txtInsDept" Then lblInsDept.Tag = strSelCode
    
End Function

Private Sub imgHelpCustomer_Click()
    Call doSelCustomer
End Sub



Private Function doSellocation(blnFlag As Boolean, txtName As Control)
Dim strsql As String
    strsql = " Select T_AName,T_sourceid FROM tbl_Area Order By T_AName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Location List", Replace(Trim(txtName), "'", "''"), blnFlag)
    txtName.Text = strSelName
    If txtName.Name = "txtOrgLoc" Then lblOrgLoc.Tag = strSelCode
    If txtName.Name = "txtSupLoc" Then lblSuppLoc.Tag = strSelCode
'    If txtName.Name = "txtSunDespLoc" Then lblSunDespLoc.Tag = strSelCode
    
End Function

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
      
      
      
    Call frmLstVew.dolvwcommonadd(strsql, "Department List", Replace(Trim(txtPrdModel), "'", "''"), blnFlag)
    txtPrdModel = strSelName
    txtPrdModel.Tag = strSelCode
    
End Function


Private Function doSelType(blnFlag As Boolean)
Dim strsql As String

    If cboProdCat = "" Then
       Call doMsgDisplay("ASSL2010", "Product Category")
       Exit Function
    End If

    strsql = " Select T_MType,N_recordid FROM Tbl_Machine_Type "
      
    If cboProdCat.ListIndex = 0 Then strsql = strsql & "  Where T_Flag ='M'"
    
    If cboProdCat.ListIndex = 1 Then strsql = strsql & "  Where T_Flag ='P'"
    
    If cboProdCat.ListIndex = 2 Then strsql = strsql & "  Where T_Flag ='S'"
    
    If cboProdCat.ListIndex = 3 Then strsql = strsql & "  Where T_Flag ='N'"
      
    strsql = strsql & "  Order By T_MType "
      
    Call frmLstVew.dolvwcommonadd(strsql, "M/C Type List", Replace(Trim(txtPrdType), "'", "''"), blnFlag)
    txtPrdType = strSelName
    txtPrdType.Tag = strSelCode
    
'    txtPrdModel = ""
    
End Function
'
'Private Function doSelDtlModel(blnFlag As Boolean)
'Dim strsql As String
'
'    If Trim(txtprdtyp) = "" Then
'       Call doMsgDisplay("ASSL2010", "Product Type")
'       Exit Function
'    ElseIf Trim(txtPrdMak) = "" Then
'       Call doMsgDisplay("ASSL2010", "Product Make")
'       Exit Function
'    End If
'
'    strsql = " Select t_machinemodelname,N_recordid FROM Tbl_machine_model Where " & _
'             " t_mtype ='" & Trim(txtprdtyp) & "' And t_vendorname ='" & Trim(txtPrdMak) & "' " & _
'             " Order By t_machinemodelname "
'
'
'    Call frmLstVew.dolvwcommonadd(strsql, "Department List", Replace(Trim(txtPrdMdl), "'", "''"), blnFlag)
'    txtPrdMdl = strSelName
'    txtPrdMdl.Tag = strSelCode
'
'End Function

'Private Function doSelDtlType(blnFlag As Boolean)
'Dim strsql As String
'
'    If cboProdDtlCat = "" Then
'       Call doMsgDisplay("ASSL2010", "Product Category")
'       Exit Function
'    End If
'
'    strsql = " Select T_MType,N_recordid FROM Tbl_Machine_Type "
'
'    If cboProdDtlCat.ListIndex = 0 Then strsql = strsql & "  Where T_Flag ='M'"
'
'    If cboProdDtlCat.ListIndex = 1 Then strsql = strsql & "  Where T_Flag ='P'"
'
'    If cboProdDtlCat.ListIndex = 2 Then strsql = strsql & "  Where T_Flag ='S'"
'
'    strsql = strsql & "  Order By T_MType "
'
'    Call frmLstVew.dolvwcommonadd(strsql, "M/C Type List", Replace(Trim(txtprdtyp), "'", "''"), blnFlag)
'    txtprdtyp = strSelName
'    txtprdtyp.Tag = strSelCode
'
'    txtPrdModel = ""
'
'End Function

'Private Function doSelSerType(blnFlag As Boolean, Index As Integer)
'Dim strsql As String
'
'    strsql = "Select T_Servicetype,N_recordid From tbl_ServiceType Order By N_recordid "
'
'    Call frmLstVew.dolvwcommonadd(strsql, "Service Type", Replace(Trim(txtServType(Index)), "'", "''"), blnFlag)
'    txtServType(Index) = strSelName
'
'End Function


Private Sub lstCommon_Click()
    If lstCommon.SelectedItem Is Nothing Then Exit Sub
    txtCustomerName = lstCommon.SelectedItem
    txtDept = lstCommon.SelectedItem.SubItems(1)
    txtArea = lstCommon.SelectedItem.SubItems(2)
    
    lblCustName.Tag = lstCommon.SelectedItem.SubItems(3)
    lblDept.Tag = lstCommon.SelectedItem.SubItems(4)
    lblArea.Tag = lstCommon.SelectedItem.SubItems(5)
    
End Sub

Private Sub lvwInstallation_DblClick()
    Call cmdAction_Click(3)
End Sub

'Private Sub mnvDate_DateClick(ByVal DateClicked As Date)
'    If strDateFlag = "InstDate" Then
'        txtInstStDt = Format(mnvDate.Value, glblDateFormat)
'    ElseIf strDateFlag = "Despatch" Then
'        txtDespatchedDt = Format(mnvDate.Value, glblDateFormat)
'    End If
'
'    mnvDate.Visible = False
'End Sub

Private Sub msfEntryDtl_DblClick()
    If msfEntryDtl.Col = 1 And msfEntryDtl.Row > 0 Then
       fraCtlDtl.Enabled = True
       Call doAssignDtls
       If txtCustArea.Enabled = True Then txtCustArea.SetFocus
    End If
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
     .Text = "Warr Start Date"
             
     .Col = 8
     .ColWidth(8) = 900
     .Text = "Months"
             
     .Col = 9
     .ColWidth(9) = 2000
     .Text = "Warr End Date"
             
     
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
     .Text = "Config SNo."
     
     .Col = 1
     .ColWidth(1) = 285
     .Text = " " 'image
     
     .Col = 2
     .ColWidth(2) = 1500
     .Text = "Inst Area"
         
     .Col = 3
     .ColWidth(3) = 1500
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
     .ColWidth(10) = 1500
     .Text = "M/C No."
           
     .Col = 11
     .ColWidth(11) = 1500
     .Text = "Sales Price"
            
     .Col = 12
     .ColWidth(12) = 1500
     .Text = "AMC Value"
      
     .Col = 13
     .ColWidth(13) = 0
     .Text = "Dollar Value"
            
     .Col = 14
     .ColWidth(14) = 0
     .Text = "Comp/Carryin"
       
     .Col = 15
     .ColWidth(15) = 1500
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
     .Text = "Midel Id"
     
     .Col = 28
     .ColWidth(28) = 0
     .Text = "SP"
     

End With
End Sub


Private Function doAssignDtls()
Dim iLoop As Integer

    With msfEntryDtl
         iLoop = .Row
         txtCustArea = .TextMatrix(iLoop, 2)
         txtCustDept = .TextMatrix(iLoop, 3)
         lblMcNo.Tag = iLoop
         txtAddress = .TextMatrix(iLoop, 4)
         If .TextMatrix(iLoop, 5) <> "" Then cboProdCat = .TextMatrix(iLoop, 5)
         txtPrdType = .TextMatrix(iLoop, 6)
         txtPrdMake = .TextMatrix(iLoop, 7)
         txtPrdModel = .TextMatrix(iLoop, 8)
         txtConfig = .TextMatrix(iLoop, 9)
         txtMcNumber = .TextMatrix(iLoop, 10)
         txtSalePrice = .TextMatrix(iLoop, 11)
         txtAmcValue = .TextMatrix(iLoop, 12)
         If .TextMatrix(iLoop, 13) <> "" Then cboDollarOrd = .TextMatrix(iLoop, 13)
         If .TextMatrix(iLoop, 14) <> "" Then cboCarryIn = .TextMatrix(iLoop, 14)
         txtOlsrRefNo = .TextMatrix(iLoop, 15)
         txtInvNo = .TextMatrix(iLoop, 16)
         If .TextMatrix(iLoop, 17) <> "" Then cboLocPurchase = .TextMatrix(iLoop, 17)
         txtDespatchedDt = .TextMatrix(iLoop, 18)
         txtDespatchedFrom = .TextMatrix(iLoop, 19)
         txtInstStDt = .TextMatrix(iLoop, 20)
         txtmths = .TextMatrix(iLoop, 21)
         txtInstEndDt = .TextMatrix(iLoop, 22)
         If .TextMatrix(iLoop, 23) <> "" Then cboInstallType = .TextMatrix(iLoop, 23)
'         lblCstArea.Tag = .TextMatrix(iLoop, 24)
'         lblCstDept.Tag = .TextMatrix(iLoop, 25)
         txtQty = 1
    End With
End Function

Private Sub lvwInstallation_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
    lvwInstallation.SortKey = ColumnHeader.Index - 1
    ' Set Sorted to True to sort the list.
    lvwInstallation.Sorted = True
End Sub

Private Sub txtAddress_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtArea_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustArea_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustomerName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtsearch_Change()
    Call doSelCustomer
End Sub
