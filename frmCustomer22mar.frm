VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmCustomer 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "HO CUSTOMER"
   ClientHeight    =   7365
   ClientLeft      =   45
   ClientTop       =   285
   ClientWidth     =   11610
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
   ScaleHeight     =   7365
   ScaleWidth      =   11610
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraCustName 
      BorderStyle     =   0  'None
      Height          =   6855
      Left            =   7320
      TabIndex        =   78
      Top             =   2400
      Visible         =   0   'False
      Width           =   4935
      Begin VB.CommandButton cmdCustOK 
         Caption         =   "Ok"
         Height          =   315
         Left            =   2640
         Style           =   1  'Graphical
         TabIndex        =   80
         Top             =   1800
         Width           =   975
      End
      Begin VB.CommandButton cmdCustCancel 
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   315
         Left            =   3720
         Style           =   1  'Graphical
         TabIndex        =   81
         Top             =   1800
         Width           =   975
      End
      Begin VB.TextBox txtName 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   79
         Tag             =   "Customer Name"
         Top             =   960
         Width           =   3015
      End
      Begin VB.TextBox txtCode 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   1560
         Locked          =   -1  'True
         MaxLength       =   10
         TabIndex        =   82
         Tag             =   "Country Name"
         Top             =   600
         Width           =   1215
      End
      Begin MSComctlLib.ListView lstCommon 
         Height          =   4335
         Left            =   240
         TabIndex        =   89
         Top             =   2280
         Width           =   4455
         _ExtentX        =   7858
         _ExtentY        =   7646
         View            =   3
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   16777215
         BorderStyle     =   1
         Appearance      =   0
         NumItems        =   1
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Text            =   "CUSTOMER LIST"
            Object.Width           =   7409
         EndProperty
      End
      Begin VB.Shape Shape3 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   6705
         Left            =   120
         Top             =   120
         Width           =   4695
      End
      Begin VB.Label lblTitleArea 
         BackStyle       =   0  'Transparent
         Caption         =   "INSERT"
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
         Height          =   255
         Left            =   2400
         TabIndex        =   87
         Top             =   240
         Width           =   855
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   3
         Left            =   1440
         TabIndex        =   86
         Top             =   1005
         Width           =   105
      End
      Begin VB.Label lblArea 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cust Name"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   240
         TabIndex        =   85
         Top             =   982
         Width           =   1065
      End
      Begin VB.Label lblCode 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cust ID"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   240
         TabIndex        =   84
         Top             =   615
         Width           =   735
      End
      Begin VB.Label lblName 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Parent Group"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   240
         TabIndex        =   83
         Top             =   1335
         Width           =   1290
      End
   End
   Begin VB.Frame fraCust 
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
      Height          =   7140
      Left            =   0
      TabIndex        =   45
      Top             =   0
      Visible         =   0   'False
      Width           =   11775
      Begin VB.TextBox txtParentGrp 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   95
         Tag             =   "Manager's Name"
         Top             =   1320
         Width           =   2760
      End
      Begin VB.TextBox txtLocation 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   30
         TabIndex        =   92
         Tag             =   "Location Name"
         Top             =   960
         Width           =   3015
      End
      Begin VB.TextBox txtoldarea 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   91
         ToolTipText     =   "Customer ID"
         Top             =   2010
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.TextBox txtolddept 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   90
         ToolTipText     =   "Customer ID"
         Top             =   1680
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.CommandButton cmdCustInsert 
         Caption         =   "Insert"
         Height          =   285
         Left            =   5500
         Style           =   1  'Graphical
         TabIndex        =   88
         Top             =   840
         Visible         =   0   'False
         Width           =   960
      End
      Begin VB.CommandButton cmdAreaInsert 
         Caption         =   "Insert"
         Height          =   285
         Left            =   5500
         Style           =   1  'Graphical
         TabIndex        =   76
         Top             =   1890
         Visible         =   0   'False
         Width           =   960
      End
      Begin VB.CommandButton cmdInsert 
         Caption         =   "Insert"
         Height          =   285
         Left            =   5500
         Style           =   1  'Graphical
         TabIndex        =   74
         Top             =   1560
         Visible         =   0   'False
         Width           =   960
      End
      Begin VB.TextBox txtCustDept 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         TabIndex        =   18
         Tag             =   "Customer Department"
         Top             =   1680
         Width           =   2985
      End
      Begin VB.TextBox txtCustArea 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         TabIndex        =   19
         Tag             =   "CustomerArea Name"
         Top             =   2010
         Width           =   2985
      End
      Begin VB.TextBox txtParentGrp1 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   600
         Locked          =   -1  'True
         TabIndex        =   17
         Tag             =   "Ho Customer Name"
         Top             =   6960
         Visible         =   0   'False
         Width           =   4305
      End
      Begin VB.TextBox txtLst 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   20
         TabIndex        =   33
         Tag             =   "LST No"
         ToolTipText     =   "Max Length Is 20"
         Top             =   5760
         Width           =   4335
      End
      Begin VB.TextBox txtCst 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   20
         TabIndex        =   34
         Tag             =   "CST No"
         ToolTipText     =   "Max Length Is 20"
         Top             =   6120
         Width           =   4335
      End
      Begin VB.TextBox txtCustName 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   16
         Tag             =   "Customer Name"
         ToolTipText     =   "Maximum Length 50"
         Top             =   600
         Width           =   3000
      End
      Begin VB.TextBox txtCustTelNo 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   25
         TabIndex        =   27
         Tag             =   "Telephone No"
         ToolTipText     =   "Maximum length 25"
         Top             =   4020
         Width           =   4335
      End
      Begin VB.TextBox txtCustFaxNo 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   12
         TabIndex        =   28
         Tag             =   "Fax No"
         ToolTipText     =   "Maximum length 12"
         Top             =   4365
         Width           =   4335
      End
      Begin VB.TextBox txtCustState 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   20
         TabIndex        =   25
         Tag             =   "Customer State"
         ToolTipText     =   "Max Length Is 20"
         Top             =   3690
         Width           =   1920
      End
      Begin VB.TextBox txtCustID 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   14
         ToolTipText     =   "Customer ID"
         Top             =   255
         Width           =   1455
      End
      Begin VB.TextBox txtCustPlace 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   20
         TabIndex        =   23
         Tag             =   "Customer Place"
         ToolTipText     =   "Max Length Is 20"
         Top             =   3360
         Width           =   2175
      End
      Begin VB.TextBox txtLandmark 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   32
         Tag             =   "Landmark"
         ToolTipText     =   "Maximum Length 50"
         Top             =   5415
         Width           =   4335
      End
      Begin VB.CommandButton cmdCancel 
         Appearance      =   0  'Flat
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   300
         Left            =   5400
         Style           =   1  'Graphical
         TabIndex        =   36
         Top             =   6420
         Width           =   1000
      End
      Begin VB.CommandButton cmdOk 
         Caption         =   "Ok"
         Height          =   300
         Left            =   4320
         Style           =   1  'Graphical
         TabIndex        =   35
         Top             =   6420
         Width           =   1000
      End
      Begin VB.TextBox txtContactPerson 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   30
         TabIndex        =   20
         Tag             =   "Contact Person"
         ToolTipText     =   "Maximum Length 30"
         Top             =   2340
         Width           =   4335
      End
      Begin VB.TextBox txtCustCell 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   12
         TabIndex        =   29
         Tag             =   "Mobile No"
         ToolTipText     =   "Maximum length 12"
         Top             =   4710
         Width           =   2175
      End
      Begin VB.TextBox txtCustEmail 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   31
         Tag             =   "EMail"
         ToolTipText     =   "Maximum Length 50"
         Top             =   5055
         Width           =   4335
      End
      Begin VB.TextBox txtCustCity 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5040
         MaxLength       =   20
         TabIndex        =   24
         Tag             =   "Customer City"
         ToolTipText     =   "Max Length Is 20"
         Top             =   3360
         Width           =   1455
      End
      Begin VB.TextBox txtCustPager 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5040
         MaxLength       =   12
         TabIndex        =   30
         Tag             =   "Pager No"
         ToolTipText     =   "Maximum length 12"
         Top             =   4710
         Width           =   1455
      End
      Begin VB.TextBox txtCustPIN 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5040
         MaxLength       =   6
         TabIndex        =   26
         Tag             =   "Customer Pin Code"
         ToolTipText     =   "Maximum Length 6"
         Top             =   3690
         Width           =   1455
      End
      Begin VB.TextBox txtCustAdd2 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   22
         Tag             =   "Customer Address2"
         ToolTipText     =   "Maximum Length 50"
         Top             =   3030
         Width           =   4335
      End
      Begin VB.TextBox txtCustAdd1 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   21
         Tag             =   "Customer Address1"
         ToolTipText     =   "Maximum Length 50"
         Top             =   2700
         Width           =   4335
      End
      Begin VB.ComboBox cmbCustType 
         Height          =   315
         Left            =   4800
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Tag             =   "Customer Type"
         Top             =   240
         Width           =   1695
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   4
         Left            =   1920
         TabIndex        =   96
         Top             =   1320
         Width           =   105
      End
      Begin VB.Image imHelpParGroup 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   4920
         Stretch         =   -1  'True
         Top             =   1320
         Width           =   255
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   1
         Left            =   1920
         TabIndex        =   94
         Top             =   1080
         Width           =   105
      End
      Begin VB.Label lbllocation 
         AutoSize        =   -1  'True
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
         Left            =   960
         TabIndex        =   93
         Top             =   1080
         Width           =   825
      End
      Begin VB.Image imgHelpLoc 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   5160
         Stretch         =   -1  'True
         Top             =   960
         Width           =   255
      End
      Begin VB.Image imgHelpCustomer 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   5160
         Stretch         =   -1  'True
         Top             =   600
         Width           =   255
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   1920
         TabIndex        =   77
         Top             =   645
         Width           =   105
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   2
         Left            =   1920
         TabIndex        =   73
         Top             =   2055
         Width           =   105
      End
      Begin VB.Label lblCustArea 
         AutoSize        =   -1  'True
         Caption         =   "Area Name"
         Height          =   195
         Left            =   240
         TabIndex        =   72
         Top             =   2040
         Width           =   960
      End
      Begin VB.Image imgHelpCstArea 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   5145
         Stretch         =   -1  'True
         Top             =   2010
         Width           =   255
      End
      Begin VB.Label lblHoCustomer 
         AutoSize        =   -1  'True
         Caption         =   "Parent Group"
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
         Left            =   480
         TabIndex        =   71
         Top             =   1320
         Width           =   1290
      End
      Begin VB.Image imgHelpCustomerGrp 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   5145
         Stretch         =   -1  'True
         Top             =   1680
         Width           =   255
      End
      Begin VB.Label lblCustDept 
         AutoSize        =   -1  'True
         Caption         =   "Cust Dept/Branch"
         Height          =   195
         Left            =   240
         TabIndex        =   70
         Top             =   1725
         Width           =   1530
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "LST No."
         Height          =   195
         Left            =   240
         TabIndex        =   69
         Top             =   5805
         Width           =   660
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "CST No."
         Height          =   195
         Left            =   240
         TabIndex        =   68
         Top             =   6165
         Width           =   705
      End
      Begin VB.Image imgHelpManage 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   4080
         Stretch         =   -1  'True
         Top             =   3690
         Width           =   255
      End
      Begin VB.Label lblCust 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000004&
         Caption         =   "CUSTOMER CREATION"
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
         Left            =   2280
         TabIndex        =   67
         Top             =   60
         Width           =   2085
      End
      Begin VB.Label lblContactPerson 
         AutoSize        =   -1  'True
         Caption         =   "Contact person"
         Height          =   195
         Index           =   1
         Left            =   240
         TabIndex        =   66
         Top             =   2370
         Width           =   1305
      End
      Begin VB.Label lblReq 
         AutoSize        =   -1  'True
         Caption         =   "Required"
         Height          =   195
         Index           =   0
         Left            =   360
         TabIndex        =   65
         Top             =   6473
         Width           =   765
      End
      Begin VB.Label lblRemarks 
         Caption         =   "Landmark"
         Height          =   195
         Index           =   39
         Left            =   240
         TabIndex        =   64
         Top             =   5460
         Width           =   1005
      End
      Begin VB.Label lblCell 
         AutoSize        =   -1  'True
         Caption         =   "Mobile"
         Height          =   195
         Index           =   13
         Left            =   240
         TabIndex        =   63
         Top             =   4755
         Width           =   540
      End
      Begin VB.Label lblEmail 
         AutoSize        =   -1  'True
         Caption         =   "EMail"
         Height          =   195
         Index           =   22
         Left            =   240
         TabIndex        =   62
         Top             =   5100
         Width           =   435
      End
      Begin VB.Label lblTelephone 
         AutoSize        =   -1  'True
         Caption         =   "Telephone"
         Height          =   195
         Index           =   21
         Left            =   240
         TabIndex        =   61
         Top             =   4065
         Width           =   885
      End
      Begin VB.Label lblPlace 
         AutoSize        =   -1  'True
         Caption         =   "Place"
         Height          =   195
         Index           =   34
         Left            =   240
         TabIndex        =   60
         Top             =   3405
         Width           =   570
      End
      Begin VB.Label lblCity 
         AutoSize        =   -1  'True
         Caption         =   "City"
         Height          =   195
         Index           =   29
         Left            =   4440
         TabIndex        =   59
         Top             =   3405
         Width           =   345
      End
      Begin VB.Label lblFax 
         AutoSize        =   -1  'True
         Caption         =   "Fax"
         Height          =   195
         Index           =   18
         Left            =   240
         TabIndex        =   58
         Top             =   4410
         Width           =   300
      End
      Begin VB.Label lblPager 
         AutoSize        =   -1  'True
         Caption         =   "Pager"
         Height          =   195
         Index           =   17
         Left            =   4440
         TabIndex        =   57
         Top             =   4755
         Width           =   495
      End
      Begin VB.Label lblState 
         AutoSize        =   -1  'True
         Caption         =   "State"
         Height          =   195
         Index           =   30
         Left            =   240
         TabIndex        =   56
         Top             =   3735
         Width           =   450
      End
      Begin VB.Label lblPin 
         AutoSize        =   -1  'True
         Caption         =   "PIN"
         Height          =   195
         Index           =   28
         Left            =   4440
         TabIndex        =   55
         Top             =   3720
         Width           =   300
      End
      Begin VB.Label lblStarCompany 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   2
         Left            =   1920
         TabIndex        =   54
         Top             =   3735
         Width           =   105
      End
      Begin VB.Label lblAddress 
         AutoSize        =   -1  'True
         Caption         =   "Address"
         Height          =   195
         Index           =   4
         Left            =   240
         TabIndex        =   53
         Top             =   2745
         Width           =   690
      End
      Begin VB.Label lblCustomerName 
         AutoSize        =   -1  'True
         Caption         =   "Customer Name"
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
         Left            =   240
         TabIndex        =   52
         Top             =   645
         Width           =   1545
      End
      Begin VB.Label lblStarCompany 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   4605
         TabIndex        =   51
         Top             =   300
         Width           =   105
      End
      Begin VB.Label lblStarCompany 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   1
         Left            =   1920
         TabIndex        =   50
         Top             =   2745
         Width           =   225
      End
      Begin VB.Label lblCustType 
         AutoSize        =   -1  'True
         Caption         =   "Cust Type"
         Height          =   195
         Index           =   45
         Left            =   3720
         TabIndex        =   49
         Top             =   300
         Width           =   870
      End
      Begin VB.Label lblCustomerid 
         AutoSize        =   -1  'True
         Caption         =   "Customer ID"
         Height          =   195
         Index           =   40
         Left            =   240
         TabIndex        =   48
         Top             =   300
         Width           =   1110
      End
      Begin VB.Label lblCustomer 
         AutoSize        =   -1  'True
         Caption         =   "Enquiry ID"
         Height          =   195
         Index           =   0
         Left            =   2880
         TabIndex        =   47
         Top             =   -3210
         Width           =   915
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   9
         Left            =   240
         TabIndex        =   46
         Top             =   6473
         Width           =   105
      End
      Begin VB.Shape Shape1 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   6705
         Left            =   120
         Top             =   120
         Width           =   6495
      End
   End
   Begin VB.Frame fraPanel 
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   7095
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11775
      Begin VB.CommandButton cmdAction 
         Caption         =   "Insert"
         Height          =   255
         Index           =   0
         Left            =   0
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   1440
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Modify"
         Height          =   255
         Index           =   1
         Left            =   2088
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   1440
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Delete"
         Height          =   255
         Index           =   2
         Left            =   10320
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   1440
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Print"
         Height          =   255
         Index           =   4
         Left            =   8352
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   1440
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Close"
         Height          =   255
         Index           =   5
         Left            =   4200
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   1440
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "View"
         Height          =   255
         Index           =   3
         Left            =   6264
         Style           =   1  'Graphical
         TabIndex        =   11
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
         TabIndex        =   38
         Top             =   375
         Width           =   11295
         Begin VB.TextBox txtCustomer 
            Appearance      =   0  'Flat
            Height          =   285
            Index           =   4
            Left            =   8640
            TabIndex        =   5
            Top             =   480
            Width           =   1425
         End
         Begin VB.TextBox txtCustomer 
            Appearance      =   0  'Flat
            Height          =   285
            Index           =   0
            Left            =   120
            TabIndex        =   1
            Top             =   480
            Width           =   2415
         End
         Begin VB.TextBox txtCustomer 
            Appearance      =   0  'Flat
            Height          =   285
            Index           =   1
            Left            =   2640
            TabIndex        =   2
            Top             =   480
            Width           =   2295
         End
         Begin VB.TextBox txtCustomer 
            Appearance      =   0  'Flat
            Height          =   285
            Index           =   2
            Left            =   4980
            TabIndex        =   3
            Top             =   480
            Width           =   1815
         End
         Begin VB.CommandButton cmdGo 
            Caption         =   "Reset"
            Height          =   285
            Index           =   1
            Left            =   10200
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   480
            Width           =   1000
         End
         Begin VB.CommandButton cmdGo 
            Caption         =   "Start"
            Height          =   285
            Index           =   0
            Left            =   10200
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   150
            Width           =   1000
         End
         Begin VB.TextBox txtCustomer 
            Appearance      =   0  'Flat
            Height          =   285
            Index           =   3
            Left            =   6870
            TabIndex        =   4
            Top             =   480
            Width           =   1665
         End
         Begin VB.Label lblCutomer 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Type"
            Height          =   195
            Index           =   0
            Left            =   8640
            TabIndex        =   75
            Top             =   240
            Width           =   420
         End
         Begin VB.Label lblCutomer 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Customer Name"
            Height          =   195
            Index           =   4
            Left            =   120
            TabIndex        =   42
            Top             =   240
            Width           =   1395
         End
         Begin VB.Label lblCutomer 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Customer Department"
            Height          =   195
            Index           =   5
            Left            =   2730
            TabIndex        =   41
            Top             =   240
            Width           =   1920
         End
         Begin VB.Label lblCutomer 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Parent Group"
            Height          =   195
            Index           =   6
            Left            =   5145
            TabIndex        =   40
            Top             =   240
            Width           =   1140
         End
         Begin VB.Label lblCutomer 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Area"
            Height          =   195
            Index           =   7
            Left            =   6870
            TabIndex        =   39
            Top             =   240
            Width           =   405
         End
      End
      Begin VB.CommandButton cmdDesign 
         Enabled         =   0   'False
         Height          =   975
         Left            =   0
         TabIndex        =   43
         Top             =   360
         Width           =   11535
      End
      Begin MSComctlLib.ListView lvwCustomer 
         Height          =   5040
         Left            =   0
         TabIndex        =   44
         Top             =   1800
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   8890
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
         NumItems        =   8
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Text            =   "Sr.#"
            Object.Width           =   1059
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "Code"
            Object.Width           =   2117
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "Type"
            Object.Width           =   2117
         EndProperty
         BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   3
            Text            =   "Customer Name"
            Object.Width           =   4145
         EndProperty
         BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   4
            Text            =   "Customer Dept."
            Object.Width           =   3175
         EndProperty
         BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   5
            Text            =   "Parent Group"
            Object.Width           =   4057
         EndProperty
         BeginProperty ColumnHeader(7) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   6
            Text            =   "Area"
            Object.Width           =   3175
         EndProperty
         BeginProperty ColumnHeader(8) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   7
            Text            =   "Record Id"
            Object.Width           =   0
         EndProperty
      End
      Begin VB.Label lblFormHeading 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "CUSTOMER MASTER"
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   0
         TabIndex        =   37
         Top             =   0
         Width           =   11535
      End
   End
End
Attribute VB_Name = "frmCustomer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Program for Area Manager Form
'Date Created  :    09-Dec-2002
'Programmer    :    Joseph John

Option Explicit
Dim strMode As String
   Dim x As Integer


Private Sub cmbCustType_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cmdAction_Click(Index As Integer)
Dim strMsg As String
Call doEnable(True)
Call doClear(Me)

lblCustDept.Tag = ""
lblCustArea.Tag = ""
lblHoCustomer.Tag = ""
cmbCustType.ListIndex = -1
cmdCustInsert.Enabled = True

    Select Case Index
           Case 0
                strMode = "INSERT"
                
           Case 1
                strMode = "MODIFY"
                If lvwCustomer.SelectedItem Is Nothing Then Exit Sub
             
                 x = lvwCustomer.SelectedItem.Index
                 'MsgBox x
                Call doLoadrecord
                cmdCustInsert.Enabled = False
           Case 2
                strMode = "DELETE"
                If lvwCustomer.SelectedItem Is Nothing Then Exit Sub
                strMsg = MsgBox("Do You Want To Delete The Record", vbYesNo, "CSMS")
                If strMsg = vbYes Then Call doDeleterecord
                lvwCustomer.ListItems.Clear
                Exit Sub
                
           Case 3
                strMode = "VIEW"
                If lvwCustomer.SelectedItem Is Nothing Then Exit Sub
                Call doLoadrecord
                Call doEnable(False)
                cmdCustInsert.Enabled = False
                
           Case 4
                strMode = "PRINT"
                Call doPrintLocalCust
                Exit Sub
                
           Case 5
               End
                Exit Sub
     End Select

'Call doLockfrm(Me)
fraCust.Visible = True
fraCust.Enabled = True
lblCust.Caption = strMode
If cmbCustType.Enabled = True Then cmbCustType.SetFocus

End Sub

Private Function doDeleterecord()
Dim adrsCustomer As New ADODB.Recordset
Dim adrsCode As New ADODB.Recordset
Dim strRecordId As Integer
Dim strCustCode As String
Dim strDeptcode As String
Dim strAreaCode As String
Dim strsql As String

    strCustCode = lvwCustomer.SelectedItem.SubItems(1)
    strRecordId = lvwCustomer.SelectedItem.SubItems(7)
    
    strsql = " Select T_DeptCode ,T_AreaCode  From tbl_Customer  where N_recordID =" & strRecordId & ""
    Call doSqlSelect(strsql, adrsCode)
    
    If adrsCode.RecordCount > 0 Then
       strDeptcode = adrsCode("T_DeptCode")
       strAreaCode = adrsCode("T_AreaCode")
    End If
    
    strsql = "Select T_CustCode from tbl_installation where  T_CustCode = '" & strCustCode & "' And  " & _
             " T_AreaCode = '" & strAreaCode & "' And  T_DeptCode = '" & strDeptcode & "'"
    Call doSqlSelect(strsql, adrsCustomer)
    
    If adrsCustomer.RecordCount > 0 Then
       Call doMsgDisplay("ASSL9999", "Reference Exist In Installation - Can't Be Deleted")
       Exit Function
    End If
    
    strsql = "Select T_CustCode from Tbl_Amc_Header where  T_CustCode = '" & strCustCode & "' And  " & _
             " T_AreaCode = '" & strAreaCode & "' And  T_DeptCode = '" & strDeptcode & "'"
    Call doSqlSelect(strsql, adrsCustomer)
    
    If adrsCustomer.RecordCount > 0 Then
       Call doMsgDisplay("ASSL9999", "Reference Exist In AMC - Can't Be Deleted")
       Exit Function
    End If
           
    strsql = "Select T_CustCode from Tbl_CallHeader where  T_CustCode = '" & strCustCode & "'  And  " & _
             " T_CustArea = '" & lvwCustomer.SelectedItem.SubItems(6) & "' And  T_CustDept = '" & lvwCustomer.SelectedItem.SubItems(4) & "'"
    Call doSqlSelect(strsql, adrsCustomer)
    
    If adrsCustomer.RecordCount > 0 Then
       Call doMsgDisplay("ASSL9999", "Reference Exist In CallHandling - Can't Be Deleted")
       Exit Function
    End If
    
    
    strsql = " Delete from tbl_customer where T_CustCode = '" & strCustCode & "' And  " & _
             " T_AreaCode = '" & strAreaCode & "' And   " & _
             " T_DeptCode = '" & strDeptcode & "'"
    Call doSqlDelete(strsql)
        
    Call doMsgDisplay("ASSL2026")
'    Call doLoadrecord
    
End Function

Private Function doLoadrecord()
Dim adrsCustomer As New ADODB.Recordset
Dim adrsHoCust As New ADODB.Recordset
Dim strCustCode As String
Dim strRecordId As String

Dim strsql As String

    strCustCode = lvwCustomer.SelectedItem.SubItems(1)
    strRecordId = lvwCustomer.SelectedItem.SubItems(7)
    strsql = " Select d.T_AName,a.T_sourceid,a.T_CustName,a.T_Type,a.ho_custcode,a.T_DeptCode,b.T_DeptName, " & _
             " a.T_AreaCode,c.T_AreaName,a.T_ContactPerson1,a.T_CustAdd1,a.T_CustAdd2, " & _
             " a.T_Place,a.T_City,a.T_StateName,a.N_Pin,a.N_Phone1,a.N_Fax,a.N_Phone2,a.T_Cell," & _
             " a.T_Pager,a.T_Email,a.T_Landmark,a.T_LSTNO,a.T_CSTNO From tbl_Customer as a, " & _
             " tbl_CustDept as b, tbl_CustArea as c,tbl_area as d Where a.T_DeptCode=b.T_DeptCode And " & _
             " a.T_DeptCode = b.T_DeptCode And a.T_AreaCode = c.T_AreaCode and a.T_sourceid =d.T_sourceid And  " & _
             " a.T_CustCode ='" & strCustCode & "' AND  a.N_recordID =" & strRecordId & ""
                        
    Call doSqlSelect(strsql, adrsCustomer)
    If adrsCustomer.RecordCount > 0 Then
       adrsCustomer.MoveFirst
       If strCustCode <> "" Then txtCustID = strCustCode
       If strRecordId <> "" Then txtCustID.Tag = strRecordId
       
       If adrsCustomer("T_Type") <> "" Then cmbCustType = adrsCustomer("T_Type")
       If adrsCustomer("T_CustName") <> "" Then txtCustName = adrsCustomer("T_CustName")
       If adrsCustomer("ho_custcode") <> "" Then
          strsql = "Select ho_custname From ho_customer Where ho_custcode ='" & adrsCustomer("ho_custcode") & "'"
          Call doSqlSelect(strsql, adrsHoCust)
          If adrsHoCust.RecordCount > 0 Then
             lblHoCustomer.Tag = adrsCustomer("ho_custcode")
             txtParentGrp = adrsHoCust("ho_custname")
          End If
       End If
       
       If adrsCustomer("T_DeptName") <> "" Then
          txtCustDept = adrsCustomer("T_DeptName")
          txtolddept = adrsCustomer("T_DeptName")
       End If
       If adrsCustomer("T_DeptCode") <> "" Then
          lblCustDept.Tag = adrsCustomer("T_DeptCode")
          txtolddept.Tag = adrsCustomer("T_DeptCode")
       End If
       
       If adrsCustomer("T_AreaName") <> "" Then
          txtCustArea = adrsCustomer("T_AreaName")
          txtoldarea = adrsCustomer("T_AreaName")
       End If
       
       If adrsCustomer("T_AreaCode") <> "" Then
          lblCustArea.Tag = adrsCustomer("T_AreaCode")
          txtoldarea.Tag = adrsCustomer("T_AreaCode")
       End If
       If adrsCustomer("T_sourceid") <> "" Then
       lbllocation.Tag = adrsCustomer("T_sourceid")
       txtLocation.Text = adrsCustomer("T_AName")
       End If
       If adrsCustomer("T_ContactPerson1") <> "" Then txtContactPerson = adrsCustomer("T_ContactPerson1")
       If adrsCustomer("T_CustAdd1") <> "" Then txtCustAdd1 = adrsCustomer("T_CustAdd1")
       If adrsCustomer("T_CustAdd2") <> "" Then txtCustAdd2 = adrsCustomer("T_CustAdd2")
       If adrsCustomer("T_Place") <> "" Then txtCustPlace = adrsCustomer("T_Place")
       If adrsCustomer("T_City") <> "" Then txtCustCity = adrsCustomer("T_City")
       If adrsCustomer("T_StateName") <> "" Then txtCustState = adrsCustomer("T_StateName")
       If adrsCustomer("N_Pin") <> "" Then txtCustPIN = adrsCustomer("N_Pin")
       If adrsCustomer("N_Phone1") <> "" Then txtCustTelNo = adrsCustomer("N_Phone1")
       If adrsCustomer("N_Fax") <> "" Then txtCustFaxNo = adrsCustomer("N_Fax")
       If adrsCustomer("T_Cell") <> "" Then txtCustCell = adrsCustomer("T_Cell")
       If adrsCustomer("T_Pager") <> "" Then txtCustPager = adrsCustomer("T_Pager")
       If adrsCustomer("T_Email") <> "" Then txtCustEmail = adrsCustomer("T_Email")
       If adrsCustomer("T_Landmark") <> "" Then txtLandmark = adrsCustomer("T_Landmark")
       If adrsCustomer("T_LSTNO") <> "" Then txtLst = adrsCustomer("T_LSTNO")
       If adrsCustomer("T_CSTNO") <> "" Then txtCst = adrsCustomer("T_CSTNO")
    End If


End Function


Private Function doEnable(blnFlag As Boolean)
    
'    txtCustID.Enabled = blnFlag
    cmbCustType.Enabled = blnFlag
    txtCustName.Enabled = blnFlag
    txtParentGrp.Enabled = blnFlag
    imHelpParGroup.Enabled = blnFlag
    txtCustDept.Enabled = blnFlag
    imgHelpCustomerGrp.Enabled = blnFlag
    cmdInsert.Enabled = blnFlag
    txtCustArea.Enabled = blnFlag
    imgHelpCstArea.Enabled = blnFlag
    cmdAreaInsert.Enabled = blnFlag
    txtContactPerson.Enabled = blnFlag
    txtCustAdd1.Enabled = blnFlag
    txtCustAdd2.Enabled = blnFlag
    txtCustPlace.Enabled = blnFlag
    txtCustCity.Enabled = blnFlag
    txtCustState.Enabled = blnFlag
    imgHelpManage.Enabled = blnFlag
    txtCustPIN.Enabled = blnFlag
    txtCustTelNo.Enabled = blnFlag
    txtCustFaxNo.Enabled = blnFlag
    txtCustCell.Enabled = blnFlag
    txtCustPager.Enabled = blnFlag
    txtCustEmail.Enabled = blnFlag
    txtLandmark.Enabled = blnFlag
    txtLst.Enabled = blnFlag
    txtCst.Enabled = blnFlag
End Function

Private Sub cmdAreaInsert_Click()
      '  Call dofrmPosition(frmCstArea)
End Sub

Private Sub cmdCancel_Click()
    fraCust.Visible = False
    fraCustName.Visible = False
'    Call doUnlockfrm(Me)
End Sub

Private Sub cmdCustCancel_Click()
    fraCustName.Visible = False
    fraCustName.Enabled = False
End Sub

Private Sub cmdCustInsert_Click()
    Call doClearCust
    fraCustName.Visible = True
    fraCustName.Enabled = True
End Sub

Private Function doClearCust()
    txtCode = ""
    txtName = ""
   ' txtParGrp = ""
   ' txtParGrp.Tag = ""
    lstCommon.ListItems.Clear
End Function

Private Sub cmdCustOK_Click()
    If Trim(txtName) = "" Then
       Call doMsgDisplay("ASSL2009", "Customer Name", "Empty")
       Exit Sub
    End If
    
    If isExists("tbl_CustName", "T_CustName", Trim(txtName), " AND T_CustCode<> '" & Trim(txtCode) & "'", True) Then Exit Sub
    
    If doInserCustomer Then
       fraCustName.Visible = False
       fraCustName.Enabled = False
       
       txtCustID = Trim(txtCode)
       txtCustName = Trim(txtName)
      ' txtParentGrp = Trim(txtParGrp)
       'lblHoCustomer.Tag = Trim(txtParGrp.Tag)
       
    End If
End Sub

Private Function doInserCustomer() As Boolean
Dim strsql As String
    Call doDocgen("CUST", True)
    txtCode = udtdocInfo.docNo
    
'    strSql = " Insert InTo tbl_CustName (n_recordid,T_CustCode,ho_custcode, " & _
'             " T_CustName,T_sourceid,D_updateddate,T_usercontrolid, T_Activestatus ) VALUES ( " & _
'             " " & udtdocInfo.docRecordNo & ",'" & udtdocInfo.docNo & "'," & _
'             " '" & txtParGrp.Tag & "','" & Trim(txtName) & "','" & udtsourceInfo.strSourceID & "'," & _
'             " " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " ," & _
'             " '" & udtUserInfo.userId & "', '0')"
'
'             If doSqlInsert(strSql) Then
'                Call doMsgDisplay("ASSL2023")
'                doInserCustomer = True
'             Else
'                Call doMsgDisplay("ASSL2016")
'                doInserCustomer = False
'             End If
    

End Function

Private Sub cmdGo_Click(Index As Integer)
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

Private Sub cmdInsert_Click()
    'Call dofrmPosition(frmCstDept)
End Sub

Private Sub cmdok_Click()
    If getformValidate(Me, cmbCustType, txtCustName, txtCustDept, txtCustArea, txtCustAdd1, txtCustState) = False Then Exit Sub
    If strMode = "INSERT" Then
        If isExists("tbl_Customer", "T_CustName", Trim(txtCustName), " AND T_CustCode= '" & Trim(txtCustID) & "' AND T_AreaCode='" & lblCustArea.Tag & "' AND T_DeptCode='" & lblCustDept.Tag & "' AND T_Activestatus ='0'", True) Then Exit Sub
    ElseIf strMode = "MODIFY" Then
        If isExists("tbl_Customer", "T_CustName", Trim(txtCustName), " AND T_CustCode= '" & Trim(txtCustID) & "' AND T_AreaCode='" & lblCustArea.Tag & "' AND T_DeptCode='" & lblCustDept.Tag & "' And N_recordID <> " & txtCustID.Tag & " AND T_Activestatus ='0' ", True) Then Exit Sub
    End If
    
    If strMode = "VIEW" Then
'       Call doUnlockfrm(Me)
       fraCust.Visible = False
       Exit Sub
    End If
    
    If dodbUpdate Then
'       Call doUnlockfrm(Me)
       fraCust.Visible = False
       fraCustName.Visible = False
      lvwCustomer.ListItems.Clear
       txtCustomer(0).Text = 0
       Call doLoadData
       'lvwCustomer.FindItem(" & txtCustID & ").Index
'      lvwCustomer.FindItem = 6
'      lvwCustomer.SetFocus
'Dim itmX As ListItem
'lvwCustomer.
'lvwCustomer.FindItem(" & txtCustID & ").
lvwCustomer.ListItems(x).Selected = True
lvwCustomer.ListItems.Item(x).EnsureVisible

'lvwCustomer.ListItems(x).SetFocus
'Set the variable to the found item.
'ms lvwCustomer.FindItem(" & txtCustID & ", , , lvwPartial)

    End If
    
End Sub

Private Function dodbUpdate() As Boolean
Dim strCode As String
Dim strsql As String
'MsgBox lbllocation.Tag
    Select Case strMode
           Case "INSERT"
                strCode = txtCustID
                                        
                strsql = " Insert InTo tbl_Customer (T_CustCode,ho_custcode, " & _
                         " T_CustName,T_Type,T_AreaCode,T_DeptCode," & _
                         " T_CustAdd1,T_CustAdd2,T_Place,T_City,N_Pin,T_StateName,N_Phone1," & _
                         " N_Fax,T_Cell,T_Pager,T_Email,T_ContactPerson1," & _
                         " T_Landmark,T_LSTNO,T_CSTNO,T_Active_Or_Passive,T_sourceid , " & _
                         " D_updateddate,T_Activestatus ) VALUES (" & _
                         " '" & strCode & "','" & lblHoCustomer.Tag & "','" & Trim(txtCustName) & "'," & _
                         " '" & cmbCustType & "','" & lblCustArea.Tag & "','" & lblCustDept.Tag & "'," & _
                         " '" & Trim(txtCustAdd1) & "','" & txtCustAdd2 & "','" & Trim(txtCustPlace) & "'," & _
                         " '" & Trim(txtCustCity) & "','" & Trim(txtCustPIN) & "','" & Trim(txtCustState) & "'," & _
                         " '" & Trim(txtCustTelNo) & "','" & Trim(txtCustFaxNo) & "', " & _
                         " '" & Trim(txtCustCell) & "','" & Trim(txtCustPager) & "','" & Trim(txtCustEmail) & "'," & _
                         " '" & Trim(txtContactPerson) & "','" & Trim(txtLandmark) & "'," & _
                         " '" & Trim(txtLst) & "','" & Trim(txtCst) & "','A','" & lbllocation.Tag & "'," & _
                         " " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " ," & _
                         " '0')"
                         
                        
                If doSqlInsert(strsql) Then
                   Call doMsgDisplay("ASSL2023")
                   dodbUpdate = True
                Else
                   Call doMsgDisplay("ASSL2016")
                   dodbUpdate = False
                End If
           Case "MODIFY"
                strCode = lvwCustomer.SelectedItem.SubItems(1)
                
                
                strsql = " Update tbl_installation  set T_CustName='" & Trim(txtCustName) & "',T_AreaCode='" & lblCustArea.Tag & "', " & _
                         " T_DeptCode='" & lblCustDept.Tag & "', T_AreaName ='" & txtCustArea & "'," & _
                         " T_DeptName ='" & txtCustDept & "' where T_CustCode = '" & strCode & "' " & _
                         " And T_AreaCode = '" & txtoldarea.Tag & "' And  T_DeptCode = '" & txtolddept.Tag & "'"
                Call doSqlUpdate(strsql)
                
                strsql = " Update Tbl_Amc_Header  set T_CustName='" & Trim(txtCustName) & "',T_AreaCode='" & lblCustArea.Tag & "', " & _
                         " T_DeptCode='" & lblCustDept.Tag & "', T_AreaName ='" & txtCustArea & "'," & _
                         " T_DeptName ='" & txtCustDept & "' where  T_CustCode = '" & strCode & "' " & _
                         " And T_AreaCode = '" & txtoldarea.Tag & "' And  T_DeptCode = '" & txtolddept.Tag & "'"
                Call doSqlUpdate(strsql)
                
                strsql = " Update Tbl_CallHeader  set T_CustName='" & Trim(txtCustName) & "', T_CustArea ='" & txtCustArea & "'," & _
                         " T_CustDept ='" & txtCustDept & "' where  T_CustCode = '" & strCode & "' " & _
                         " And T_CustArea = '" & txtoldarea & "' And  T_CustDept = '" & txtolddept & "'"
                Call doSqlUpdate(strsql)
                
                
                strsql = " Update tbl_Customer Set ho_custcode='" & lblHoCustomer.Tag & "'," & _
                " T_CustName='" & Trim(txtCustName) & "',T_Type='" & cmbCustType & "'," & _
                " T_AreaCode='" & lblCustArea.Tag & "',T_DeptCode='" & lblCustDept.Tag & "'," & _
                " T_CustAdd1='" & Trim(txtCustAdd1) & "',T_CustAdd2 ='" & txtCustAdd2 & "'," & _
                " T_Place='" & Trim(txtCustPlace) & "',T_City='" & Trim(txtCustCity) & "'," & _
                " N_Pin='" & Trim(txtCustPIN) & "',T_StateName='" & Trim(txtCustState) & "'," & _
                " N_Phone1='" & Trim(txtCustTelNo) & "',N_Fax='" & Trim(txtCustFaxNo) & "'," & _
                " T_Cell='" & Trim(txtCustCell) & "',T_Pager='" & Trim(txtCustPager) & "'," & _
                " T_Email='" & Trim(txtCustEmail) & "',T_ContactPerson1='" & Trim(txtContactPerson) & "'," & _
                " T_Landmark='" & Trim(txtLandmark) & "',T_LSTNO='" & Trim(txtLst) & "'," & _
                " T_CSTNO = '" & Trim(txtCst) & "',T_sourceid ='" & lbllocation.Tag & "'," & _
                " D_updateddate=" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " " & _
                "  Where  N_recordID = " & txtCustID.Tag & ""
                'T_usercontrolid ='" & udtUserInfo.userId & "'
                If doSqlUpdate(strsql) Then
                   Call doMsgDisplay("ASSL2024")
                   dodbUpdate = True
                Else
                   Call doMsgDisplay("ASSL2016")
                   dodbUpdate = False
                End If
           
    End Select
    
End Function

Private Sub Form_Load()
    Unload frmLogin
    Call doFormSettings(Me)
    Call doLoadCustType
    mdifrmCSMS.Visible = False
    cmdAction(2).Visible = False
    cmdAction(3).Visible = False
    cmdAction(4).Visible = False
End Sub

Private Function doLoadCustType()
Dim adrsType As New ADODB.Recordset
Dim strsql As String
    strsql = "Select T_Type From tbl_Customer_type"
    Call doSqlSelect(strsql, adrsType)
    If adrsType.RecordCount > 0 Then Call doDataListAdd(adrsType, cmbCustType, "T_Type")

End Function

Private Sub imgHelpCstArea_Click()
    Call doSelCustArea(True)
End Sub

Private Function doSelCustArea(blnFlag As Boolean)
Dim strsql As String
    strsql = " Select T_AreaName,T_AreaCode FROM tbl_CustArea Order By T_AreaName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Customer Area", Replace(Trim(txtCustArea), "'", "''"), blnFlag)
    txtCustArea = strSelName
    lblCustArea.Tag = strSelCode
    
End Function


Private Sub imgHelpCustomer_Click()
    Call doSelCustomer(True)
End Sub

Private Function doSelCustomer(blnFlag As Boolean)
Dim adrsHoCustomer As New ADODB.Recordset
Dim strsql As String

    strsql = " Select T_CustName,T_CustCode FROM tbl_CustName Order By T_CustName "
    Call frmLstVew.dolvwcommonadd(strsql, "Customer List", Replace(Trim(txtCustName), "'", "''"), blnFlag)
    txtCustName = strSelName
    txtCustID = strSelCode
    lblHoCustomer.Tag = ""
    txtParentGrp = ""
    
    strsql = " Select a.ho_custcode,b.ho_custname From tbl_CustName as a, " & _
             " ho_customer as b Where a.T_CustCode ='" & strSelCode & "' And " & _
             " a.ho_custcode = b.ho_custcode"
    Call doSqlSelect(strsql, adrsHoCustomer)
    If adrsHoCustomer.RecordCount > 0 Then
       If adrsHoCustomer("ho_custcode") <> "" Then lblHoCustomer.Tag = adrsHoCustomer("ho_custcode")
       If adrsHoCustomer("ho_custname") <> "" Then txtParentGrp = adrsHoCustomer("ho_custname")
    End If
    
End Function

Private Sub imgHelpCustomerGrp_Click()
    Call doSelCustDept(True)
End Sub

Private Function doSelCustDept(blnFlag As Boolean)
Dim strsql As String
    strsql = " Select T_DeptName,T_DeptCode FROM tbl_CustDept Order By T_DeptName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Customer Department", Replace(Trim(txtCustDept), "'", "''"), blnFlag)
    txtCustDept = strSelName
    lblCustDept.Tag = strSelCode
    
End Function

Private Sub imgHelpLoc_Click()
 Call doSellocation(True)
    txtName = ""
    lblName.Tag = ""
End Sub

Private Sub imgHelpManage_Click()
    Call doSelState(True)
End Sub

Private Function doSelState(blnFlag As Boolean)
Dim strsql As String
    strsql = " Select T_StateName,N_recordid FROM tbl_State Order By T_StateName "

    Call frmLstVew.dolvwcommonadd(strsql, "State", Replace(Trim(txtCustState), "'", "''"), blnFlag)
    txtCustState = strSelName
    
End Function

Private Sub imHelpParGroup_Click()
    Call doSelParGroup(True)
End Sub

Private Function doSelParGroup(blnFlag As Boolean)
Dim strsql As String
    strsql = " Select ho_custname,ho_custcode FROM ho_customer Order By ho_custname "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Parent Customer List", Replace(Trim(txtParentGrp), "'", "''"), blnFlag)
    txtParentGrp = strSelName
   lblHoCustomer.Tag = strSelCode
End Function
'Private Sub lstCommon_Click()
'    txtName = lstCommon.SelectedItem
'End Sub

Private Sub lvwCustomer_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
   ' When a ColumnHeader object is clicked, the ListView control is
   ' sorted by the subitems of that column.
   ' Set the SortKey to the Index of the ColumnHeader - 1
   lvwCustomer.SortKey = ColumnHeader.Index - 1
   ' Set Sorted to True to sort the list.
   lvwCustomer.Sorted = True
End Sub

Private Sub lvwCustomer_DblClick()
    Call cmdAction_Click(3)
End Sub

Private Sub txtContactPerson_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCst_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustAdd1_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustAdd2_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustArea_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustArea_Validate(Cancel As Boolean)
    If Trim(txtCustArea) <> "" Then Call doSelCustArea(False)
End Sub

Private Sub txtCustCell_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustCell_KeyPress(KeyAscii As Integer)
    Call doPhoneNumControl(KeyAscii, txtCustCell)
End Sub

Private Sub txtCustCity_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustDept_Validate(Cancel As Boolean)
    If Trim(txtCustDept) <> "" Then Call doSelCustDept(False)
End Sub

Private Sub txtCustEmail_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustEmail_Validate(Cancel As Boolean)
    If Trim(txtCustEmail) <> "" Then
       If isEmail(txtCustEmail) = False Then Cancel = True
    End If
End Sub

Private Sub txtCustFaxNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustFaxNo_KeyPress(KeyAscii As Integer)
    Call doPhoneNumControl(KeyAscii, txtCustFaxNo)
End Sub

Private Sub txtCustID_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustName_Validate(Cancel As Boolean)
    If Trim(txtCustName) <> "" Then Call doSelCustomer(False)
End Sub

Private Sub txtCustomer_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        Call doLoadData
    End If
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub doLoadData()
Dim adrsCustomer As New ADODB.Recordset
Dim lstItem  As ListItem

Dim strsql As String

If Trim(txtCustomer(0)) = "" And Trim(txtCustomer(1)) = "" And Trim(txtCustomer(2)) = "" And Trim(txtCustomer(3)) = "" And Trim(txtCustomer(4)) = "" Then
   txtCustomer(0).SetFocus
   Exit Sub
End If

    strsql = " Select a.N_recordID,a.T_CustCode, a.T_CustName, a.T_Type, a.T_AreaCode, a.T_DeptCode,b.T_DeptName," & _
         " c.T_AreaName,'' as parentcust From  tbl_Customer as a, tbl_CustDept as b ,tbl_CustArea as c  " & _
         " Where a.T_AreaCode = c.T_AreaCode And a.T_DeptCode = b.T_DeptCode  AND " & _
         " (a.ho_custcode ='' Or a.ho_custcode Is Null) "

    If Trim(txtCustomer(0)) <> "" And txtCustomer(0) <> "0" Then
       strsql = strsql & " And a.T_CustName like '" & Trim(txtCustomer(0)) & "%' "
    End If
    
    If Trim(txtCustomer(1)) <> "" Then
       strsql = strsql & " And b.T_DeptName like '" & Trim(txtCustomer(1)) & "%' "
    End If
         
    If Trim(txtCustomer(3)) <> "" Then
       strsql = strsql & " And c.T_AreaName like '" & Trim(txtCustomer(3)) & "%' "
    End If
    
    If Trim(txtCustomer(4)) <> "" Then
       strsql = strsql & " And a.T_Type like '" & Trim(txtCustomer(4)) & "%' "
    End If


    strsql = strsql & " UNION "
    strsql = strsql & " Select a.N_recordID,a.T_CustCode, a.T_CustName, a.T_Type, a.T_AreaCode, a.T_DeptCode,b.T_DeptName," & _
         " c.T_AreaName,d.ho_custname as parentcust From  tbl_Customer as a,tbl_CustDept as b, " & _
         " tbl_CustArea as c,ho_customer as d Where a.T_AreaCode = c.T_AreaCode And " & _
         " a.T_DeptCode = b.T_DeptCode  AND a.ho_custcode = d.ho_custcode"


    If Trim(txtCustomer(0)) <> "" And txtCustomer(0) <> "0" Then
       strsql = strsql & " And a.T_CustName like '" & Trim(txtCustomer(0)) & "%' "
    End If
    
    If Trim(txtCustomer(1)) <> "" Then
       strsql = strsql & " And b.T_DeptName like '" & Trim(txtCustomer(1)) & "%' "
    End If
        
    If Trim(txtCustomer(3)) <> "" Then
       strsql = strsql & " And c.T_AreaName like '" & Trim(txtCustomer(3)) & "%' "
    End If
    
    If Trim(txtCustomer(4)) <> "" Then
       strsql = strsql & " And a.T_Type like '" & Trim(txtCustomer(4)) & "%' "
    End If


If Trim(txtCustomer(2)) <> "" Then
   strsql = " Select a.N_recordID,a.T_CustCode, a.T_CustName, a.T_Type, a.T_AreaCode, a.T_DeptCode,b.T_DeptName," & _
         " c.T_AreaName,d.ho_custname as parentcust From  tbl_Customer as a,tbl_CustDept as b, " & _
         " tbl_CustArea as c,ho_customer as d Where a.T_AreaCode = c.T_AreaCode And " & _
         " a.T_DeptCode = b.T_DeptCode  AND a.ho_custcode = d.ho_custcode AND " & _
         " d.ho_custname like '" & Trim(txtCustomer(2)) & "%' "

    If Trim(txtCustomer(0)) <> "" Then
       strsql = strsql & " And a.T_CustName like '" & Trim(txtCustomer(0)) & "%' "
    End If
    
    If Trim(txtCustomer(1)) <> "" Then
       strsql = strsql & " And b.T_DeptName like '" & Trim(txtCustomer(1)) & "%' "
    End If
        
    If Trim(txtCustomer(3)) <> "" Then
       strsql = strsql & " And c.T_AreaName like '" & Trim(txtCustomer(3)) & "%' "
    End If
    
    If Trim(txtCustomer(4)) <> "" Then
       strsql = strsql & " And a.T_Type like '" & Trim(txtCustomer(4)) & "%' "
    End If


End If

strsql = strsql & " Order By a.T_CustName"

Call doSqlSelect(strsql, adrsCustomer)

lvwCustomer.ListItems.Clear
If adrsCustomer.RecordCount > 0 Then
   adrsCustomer.MoveFirst
   Do Until adrsCustomer.EOF
      With lvwCustomer
           Set lstItem = .ListItems.Add(, , adrsCustomer.AbsolutePosition)
           If Not IsNull(adrsCustomer("T_CustName")) Then lstItem.SubItems(1) = adrsCustomer("T_CustCode")
           If Not IsNull(adrsCustomer("T_Type")) Then lstItem.SubItems(2) = adrsCustomer("T_Type")
           If Not IsNull(adrsCustomer("T_CustName")) Then lstItem.SubItems(3) = adrsCustomer("T_CustName")
           If Not IsNull(adrsCustomer("T_DeptName")) Then lstItem.SubItems(4) = adrsCustomer("T_DeptName")
           If Not IsNull(adrsCustomer("parentcust")) Then lstItem.SubItems(5) = adrsCustomer("parentcust")
           If Not IsNull(adrsCustomer("T_AreaName")) Then lstItem.SubItems(6) = adrsCustomer("T_AreaName")
           If Not IsNull(adrsCustomer("N_recordID")) Then lstItem.SubItems(7) = adrsCustomer("N_recordID")
           
           
           adrsCustomer.MoveNext
      End With
   Loop

  
  
   lvwCustomer.SetFocus
Else
   Call doMsgDisplay("ASSL2006")
End If
Set adrsCustomer = Nothing
Set lstItem = Nothing
End Sub


Private Sub txtCustPager_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustPager_KeyPress(KeyAscii As Integer)
    Call doPhoneNumControl(KeyAscii, txtCustPager)
End Sub

Private Sub txtCustPIN_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustPlace_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustState_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustState_Validate(Cancel As Boolean)
    If Trim(txtCustState) <> "" Then Call doSelState(False)
End Sub

Private Sub txtCustTelNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustTelNo_KeyPress(KeyAscii As Integer)
    Call doPhoneNumControl(KeyAscii, txtCustTelNo)
End Sub

Private Sub txtLandmark_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtLst_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtName_Change()
    Call doSelMasterCustomer
End Sub

Private Sub txtName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtParentGrp_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtParGrp_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtParGrp_Validate(Cancel As Boolean)
    'If Trim(txtParGrp) <> "" Then Call doSelParGroup(False)
End Sub

Private Function doSelMasterCustomer()
Dim adrsCommon As New ADODB.Recordset
Dim lstcolHead As ColumnHeader
Dim lstItmAdd As ListItem
Dim strDefault As String
Dim strsql As String

strSelName = ""
strSelCode = ""

strDefault = Replace(Trim(txtName), "'", "''")

    strsql = " Select T_CustName,T_CustCode FROM tbl_CustName "
    If strDefault <> "" Then strsql = strsql & " Where  T_CustName like '" & Trim(txtName) & "%' "
    strsql = strsql & " Order By T_CustName "
      
    Call doSqlSelect(strsql, adrsCommon)
    
    
    If adrsCommon.RecordCount > 0 Then
        adrsCommon.MoveFirst
        adrsCommon.Filter = adrsCommon(0).Name & " = '" & strDefault & "'"
        If adrsCommon.RecordCount = 1 Then
            strSelName = adrsCommon(0)
            strSelCode = adrsCommon(1)
        Else
            adrsCommon.Filter = ""
        End If
        With lstCommon
             .ListItems.Clear
             .ColumnHeaders.Clear
             Set lstcolHead = .ColumnHeaders.Add(1, , "Customer List")
             .ColumnHeaders.Item(1).Width = .Width - 100
             If adrsCommon.RecordCount > 0 Then
                adrsCommon.MoveFirst
                While Not adrsCommon.EOF
                      Set lstItmAdd = .ListItems.Add(, "Key" & Trim(adrsCommon.Fields(1)), Trim(adrsCommon.Fields(0)))
                      adrsCommon.MoveNext
                Wend
             Else
                    Set adrsCommon = Nothing
             End If
             Set lstItmAdd = Nothing
        End With
        
        Set lstItmAdd = Nothing
        Set lstcolHead = Nothing
       
    Else
        lstCommon.ListItems.Clear
    End If
    Set adrsCommon = Nothing
    
End Function

Private Function doPrintLocalCust()
'Dim Report As New Customerrpt
'Dim frmviewer As New frmReport
'Dim adrsarea As New ADODB.Recordset
'Dim strSql As String
'
'    strSql = " select a.T_CustName,b.T_DeptName,c.T_AreaName,a.T_Type,a.T_CustAdd1,a.T_CustAdd2,a.T_City,a.T_StateName from tbl_Customer as a,tbl_CustDept as b,tbl_CustArea as c where a.T_DeptCode=b.T_DeptCode and a.T_AreaCode=c.T_AreaCode"
'    Call doSqlSelect(strSql, adrsarea)
'
'    If adrsarea.RecordCount > 0 Then
'       Report.Database.Tables(1).SetDataSource adrsarea
'       frmviewer.CRCommonViewer.ReportSource = Report
'       Screen.MousePointer = vbHourglass
'       frmviewer.CRCommonViewer.ViewReport
'       Call dofrmPosition(frmviewer)
'       Screen.MousePointer = vbDefault
'    Else
'       mdifrmCSMS.staCsms.Panels(1).Text = doMsgDisplay("ASSL2007")
'    End If
'
'Set adrsarea = Nothing
End Function
Private Function doSellocation(blnFlag As Boolean)
Dim strsql As String
    strsql = " Select T_AName,T_sourceid FROM tbl_Area Order By T_AName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Location List", Replace(Trim(txtLocation), "'", "''"), blnFlag)
    txtLocation = strSelName
    lbllocation.Tag = strSelCode
        
End Function
