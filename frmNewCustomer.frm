VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmNewCustomer 
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   7365
   ClientLeft      =   15
   ClientTop       =   15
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
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraCustName 
      BorderStyle     =   0  'None
      Height          =   6855
      Left            =   6720
      TabIndex        =   55
      Top             =   360
      Visible         =   0   'False
      Width           =   4935
      Begin VB.CommandButton cmdCustOK 
         Caption         =   "Ok"
         Height          =   315
         Left            =   2640
         Style           =   1  'Graphical
         TabIndex        =   58
         Top             =   1800
         Width           =   975
      End
      Begin VB.CommandButton cmdCustCancel 
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   315
         Left            =   3720
         Style           =   1  'Graphical
         TabIndex        =   59
         Top             =   1800
         Width           =   975
      End
      Begin VB.TextBox txtName 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   56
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
         TabIndex        =   60
         Tag             =   "Country Name"
         Top             =   600
         Width           =   1215
      End
      Begin VB.TextBox txtParGrp 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   57
         Tag             =   "Manager's Name"
         Top             =   1320
         Width           =   2760
      End
      Begin MSComctlLib.ListView lstCommon 
         Height          =   4335
         Left            =   240
         TabIndex        =   68
         Top             =   2400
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
      Begin VB.Image imHelpParGroup 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   4320
         Stretch         =   -1  'True
         Top             =   1320
         Width           =   255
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
         TabIndex        =   65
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
         TabIndex        =   64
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
         TabIndex        =   63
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
         TabIndex        =   62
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
         TabIndex        =   61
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
      TabIndex        =   23
      Top             =   360
      Width           =   11775
      Begin VB.TextBox txtLocation 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   30
         TabIndex        =   69
         Tag             =   "Location Name"
         Top             =   1200
         Width           =   3015
      End
      Begin VB.CommandButton cmdCustInsert 
         Caption         =   "Insert"
         Height          =   285
         Left            =   5500
         Style           =   1  'Graphical
         TabIndex        =   66
         Top             =   840
         Visible         =   0   'False
         Width           =   960
      End
      Begin VB.CommandButton cmdAreaInsert 
         Caption         =   "Insert"
         Height          =   285
         Left            =   5500
         Style           =   1  'Graphical
         TabIndex        =   53
         Top             =   1890
         Width           =   960
      End
      Begin VB.CommandButton cmdInsert 
         Caption         =   "Insert"
         Height          =   285
         Left            =   5500
         Style           =   1  'Graphical
         TabIndex        =   52
         Top             =   1560
         Width           =   960
      End
      Begin VB.TextBox txtCustDept 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         TabIndex        =   4
         Tag             =   "Customer Department"
         Top             =   1560
         Width           =   2985
      End
      Begin VB.TextBox txtCustArea 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         TabIndex        =   5
         Tag             =   "CustomerArea Name"
         Top             =   1890
         Width           =   2985
      End
      Begin VB.TextBox txtParentGrp 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1920
         Locked          =   -1  'True
         TabIndex        =   3
         Tag             =   "Ho Customer Name"
         Top             =   2280
         Visible         =   0   'False
         Width           =   4305
      End
      Begin VB.TextBox txtLst 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   20
         TabIndex        =   19
         Tag             =   "LST No"
         ToolTipText     =   "Max Length Is 20"
         Top             =   5640
         Width           =   4335
      End
      Begin VB.TextBox txtCst 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   20
         TabIndex        =   20
         Tag             =   "CST No"
         ToolTipText     =   "Max Length Is 20"
         Top             =   6000
         Width           =   4335
      End
      Begin VB.TextBox txtCustName 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   2
         Tag             =   "Customer Name"
         ToolTipText     =   "Maximum Length 50"
         Top             =   840
         Width           =   3000
      End
      Begin VB.TextBox txtCustTelNo 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   25
         TabIndex        =   13
         Tag             =   "Telephone No"
         ToolTipText     =   "Maximum length 25"
         Top             =   3900
         Width           =   4335
      End
      Begin VB.TextBox txtCustFaxNo 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   12
         TabIndex        =   14
         Tag             =   "Fax No"
         ToolTipText     =   "Maximum length 12"
         Top             =   4245
         Width           =   4335
      End
      Begin VB.TextBox txtCustState 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   20
         TabIndex        =   11
         Tag             =   "Customer State"
         ToolTipText     =   "Max Length Is 20"
         Top             =   3570
         Width           =   1920
      End
      Begin VB.TextBox txtCustID 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         Locked          =   -1  'True
         MaxLength       =   20
         TabIndex        =   0
         ToolTipText     =   "Customer ID"
         Top             =   495
         Width           =   1455
      End
      Begin VB.TextBox txtCustPlace 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   20
         TabIndex        =   9
         Tag             =   "Customer Place"
         ToolTipText     =   "Max Length Is 20"
         Top             =   3240
         Width           =   2175
      End
      Begin VB.TextBox txtLandmark 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   18
         Tag             =   "Landmark"
         ToolTipText     =   "Maximum Length 50"
         Top             =   5295
         Width           =   4335
      End
      Begin VB.CommandButton cmdCancel 
         Appearance      =   0  'Flat
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   300
         Left            =   5400
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   6420
         Width           =   1000
      End
      Begin VB.CommandButton cmdOk 
         Caption         =   "Ok"
         Height          =   300
         Left            =   4320
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   6420
         Width           =   1000
      End
      Begin VB.TextBox txtContactPerson 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   30
         TabIndex        =   6
         Tag             =   "Contact Person"
         ToolTipText     =   "Maximum Length 30"
         Top             =   2220
         Width           =   4335
      End
      Begin VB.TextBox txtCustCell 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   12
         TabIndex        =   15
         Tag             =   "Mobile No"
         ToolTipText     =   "Maximum length 12"
         Top             =   4590
         Width           =   2175
      End
      Begin VB.TextBox txtCustEmail 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   17
         Tag             =   "EMail"
         ToolTipText     =   "Maximum Length 50"
         Top             =   4935
         Width           =   4335
      End
      Begin VB.TextBox txtCustCity 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5040
         MaxLength       =   20
         TabIndex        =   10
         Tag             =   "Customer City"
         ToolTipText     =   "Max Length Is 20"
         Top             =   3240
         Width           =   1455
      End
      Begin VB.TextBox txtCustPager 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5040
         MaxLength       =   12
         TabIndex        =   16
         Tag             =   "Pager No"
         ToolTipText     =   "Maximum length 12"
         Top             =   4590
         Width           =   1455
      End
      Begin VB.TextBox txtCustPIN 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   5040
         MaxLength       =   6
         TabIndex        =   12
         Tag             =   "Customer Pin Code"
         ToolTipText     =   "Maximum Length 6"
         Top             =   3570
         Width           =   1455
      End
      Begin VB.TextBox txtCustAdd2 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   8
         Tag             =   "Customer Address2"
         ToolTipText     =   "Maximum Length 50"
         Top             =   2910
         Width           =   4335
      End
      Begin VB.TextBox txtCustAdd1 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   50
         TabIndex        =   7
         Tag             =   "Customer Address1"
         ToolTipText     =   "Maximum Length 50"
         Top             =   2580
         Width           =   4335
      End
      Begin VB.ComboBox cmbCustType 
         Height          =   315
         Left            =   4800
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Tag             =   "Customer Type"
         Top             =   480
         Width           =   1695
      End
      Begin VB.Image imgHelpLoc 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   5160
         Stretch         =   -1  'True
         Top             =   1200
         Width           =   255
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
         TabIndex        =   71
         Top             =   1320
         Width           =   825
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   1
         Left            =   1920
         TabIndex        =   70
         Top             =   1320
         Width           =   105
      End
      Begin VB.Image imgHelpCustomer 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   5160
         Stretch         =   -1  'True
         Top             =   840
         Width           =   255
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   1920
         TabIndex        =   54
         Top             =   885
         Width           =   105
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   2
         Left            =   1920
         TabIndex        =   51
         Top             =   1935
         Width           =   105
      End
      Begin VB.Label lblCustArea 
         AutoSize        =   -1  'True
         Caption         =   "Area Name"
         Height          =   195
         Left            =   240
         TabIndex        =   50
         Top             =   1920
         Width           =   960
      End
      Begin VB.Image imgHelpCstArea 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   5145
         Stretch         =   -1  'True
         Top             =   1890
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
         Left            =   0
         TabIndex        =   49
         Top             =   2325
         Visible         =   0   'False
         Width           =   1290
      End
      Begin VB.Image imgHelpCustomerGrp 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   5145
         Stretch         =   -1  'True
         Top             =   1560
         Width           =   255
      End
      Begin VB.Label lblCustDept 
         AutoSize        =   -1  'True
         Caption         =   "Cust Dept/Branch"
         Height          =   195
         Left            =   240
         TabIndex        =   48
         Top             =   1605
         Width           =   1530
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "LST No."
         Height          =   195
         Left            =   240
         TabIndex        =   47
         Top             =   5685
         Width           =   660
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "CST No."
         Height          =   195
         Left            =   240
         TabIndex        =   46
         Top             =   6045
         Width           =   705
      End
      Begin VB.Image imgHelpManage 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   4080
         Stretch         =   -1  'True
         Top             =   3570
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
         TabIndex        =   45
         Top             =   180
         Width           =   2085
      End
      Begin VB.Label lblContactPerson 
         AutoSize        =   -1  'True
         Caption         =   "Contact person"
         Height          =   195
         Index           =   1
         Left            =   240
         TabIndex        =   44
         Top             =   2250
         Width           =   1305
      End
      Begin VB.Label lblReq 
         AutoSize        =   -1  'True
         Caption         =   "Required"
         Height          =   195
         Index           =   0
         Left            =   360
         TabIndex        =   43
         Top             =   6473
         Width           =   765
      End
      Begin VB.Label lblRemarks 
         Caption         =   "Landmark"
         Height          =   195
         Index           =   39
         Left            =   240
         TabIndex        =   42
         Top             =   5340
         Width           =   1005
      End
      Begin VB.Label lblCell 
         AutoSize        =   -1  'True
         Caption         =   "Mobile"
         Height          =   195
         Index           =   13
         Left            =   240
         TabIndex        =   41
         Top             =   4635
         Width           =   540
      End
      Begin VB.Label lblEmail 
         AutoSize        =   -1  'True
         Caption         =   "EMail"
         Height          =   195
         Index           =   22
         Left            =   240
         TabIndex        =   40
         Top             =   4980
         Width           =   435
      End
      Begin VB.Label lblTelephone 
         AutoSize        =   -1  'True
         Caption         =   "Telephone"
         Height          =   195
         Index           =   21
         Left            =   240
         TabIndex        =   39
         Top             =   3945
         Width           =   885
      End
      Begin VB.Label lblPlace 
         AutoSize        =   -1  'True
         Caption         =   "Place"
         Height          =   195
         Index           =   34
         Left            =   240
         TabIndex        =   38
         Top             =   3285
         Width           =   570
      End
      Begin VB.Label lblCity 
         AutoSize        =   -1  'True
         Caption         =   "City"
         Height          =   195
         Index           =   29
         Left            =   4440
         TabIndex        =   37
         Top             =   3285
         Width           =   345
      End
      Begin VB.Label lblFax 
         AutoSize        =   -1  'True
         Caption         =   "Fax"
         Height          =   195
         Index           =   18
         Left            =   240
         TabIndex        =   36
         Top             =   4290
         Width           =   300
      End
      Begin VB.Label lblPager 
         AutoSize        =   -1  'True
         Caption         =   "Pager"
         Height          =   195
         Index           =   17
         Left            =   4440
         TabIndex        =   35
         Top             =   4635
         Width           =   495
      End
      Begin VB.Label lblState 
         AutoSize        =   -1  'True
         Caption         =   "State"
         Height          =   195
         Index           =   30
         Left            =   240
         TabIndex        =   34
         Top             =   3615
         Width           =   450
      End
      Begin VB.Label lblPin 
         AutoSize        =   -1  'True
         Caption         =   "PIN"
         Height          =   195
         Index           =   28
         Left            =   4440
         TabIndex        =   33
         Top             =   3600
         Width           =   300
      End
      Begin VB.Label lblStarCompany 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   2
         Left            =   1920
         TabIndex        =   32
         Top             =   3615
         Width           =   105
      End
      Begin VB.Label lblAddress 
         AutoSize        =   -1  'True
         Caption         =   "Address"
         Height          =   195
         Index           =   4
         Left            =   240
         TabIndex        =   31
         Top             =   2625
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
         TabIndex        =   30
         Top             =   885
         Width           =   1545
      End
      Begin VB.Label lblStarCompany 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   4605
         TabIndex        =   29
         Top             =   540
         Width           =   105
      End
      Begin VB.Label lblStarCompany 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   1
         Left            =   1920
         TabIndex        =   28
         Top             =   2625
         Width           =   225
      End
      Begin VB.Label lblCustType 
         AutoSize        =   -1  'True
         Caption         =   "Cust Type"
         Height          =   195
         Index           =   45
         Left            =   3720
         TabIndex        =   27
         Top             =   540
         Width           =   870
      End
      Begin VB.Label lblCustomerid 
         AutoSize        =   -1  'True
         Caption         =   "Customer ID"
         Height          =   195
         Index           =   40
         Left            =   240
         TabIndex        =   26
         Top             =   540
         Width           =   1110
      End
      Begin VB.Label lblCustomer 
         AutoSize        =   -1  'True
         Caption         =   "Enquiry ID"
         Height          =   195
         Index           =   0
         Left            =   2880
         TabIndex        =   25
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
         TabIndex        =   24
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
   Begin VB.Label lblFormHeading 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "CUSTOMER MASTER"
      ForeColor       =   &H00000080&
      Height          =   285
      Left            =   0
      TabIndex        =   67
      Top             =   0
      Width           =   11535
   End
End
Attribute VB_Name = "frmNewCustomer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Program for Area Manager Form
'Date Created  :    09-Dec-2002
'Programmer    :    Joseph John

Option Explicit
Dim strMode As String

Private Sub cmbCustType_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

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
        Call dofrmPosition(frmCstArea)
End Sub

Private Sub cmdCancel_Click()
    Unload Me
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
    txtParGrp = ""
    txtParGrp.Tag = ""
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
       txtParentGrp = Trim(txtParGrp)
       lblHoCustomer.Tag = Trim(txtParGrp.Tag)
       
    End If
End Sub

Private Function doInserCustomer() As Boolean
Dim strsql As String
    Call doDocgen("CUST", True)
    txtCode = udtdocInfo.docNo
    
    strsql = " Insert InTo tbl_CustName (n_recordid,T_CustCode,ho_custcode, " & _
             " T_CustName,T_sourceid,D_updateddate,T_usercontrolid, T_Activestatus ) VALUES ( " & _
             " " & udtdocInfo.docRecordNo & ",'" & udtdocInfo.docNo & "'," & _
             " '" & txtParGrp.Tag & "','" & Trim(txtName) & "','" & udtsourceInfo.strSourceID & "'," & _
             " " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " ," & _
             " '" & udtUserInfo.userId & "', '0')"
                        
             If doSqlInsert(strsql) Then
                Call doMsgDisplay("ASSL2023")
                doInserCustomer = True
             Else
                Call doMsgDisplay("ASSL2016")
                doInserCustomer = False
             End If
    

End Function

Private Sub cmdInsert_Click()
    Call dofrmPosition(frmCstDept)
End Sub

Private Sub cmdok_Click()
    If getformValidate(Me, cmbCustType, txtCustName, txtCustDept, txtCustArea, txtCustAdd1, txtCustState) = False Then Exit Sub
    If strMode = "INSERT" Then
        If isExists("tbl_Customer", "T_CustName", Trim(txtCustName), " AND T_CustCode= '" & Trim(txtCustID) & "' AND T_AreaCode='" & lblCustArea.Tag & "' AND T_DeptCode='" & lblCustDept.Tag & "' AND T_Activestatus ='0'", True) Then Exit Sub
    ElseIf strMode = "MODIFY" Then
        If isExists("tbl_Customer", "T_CustName", Trim(txtCustName), " AND T_CustCode= '" & Trim(txtCustID) & "' AND T_AreaCode='" & lblCustArea.Tag & "' AND T_DeptCode='" & lblCustDept.Tag & "' And N_recordID <> " & txtCustID.Tag & " AND T_Activestatus ='0' ", True) Then Exit Sub
    End If
    
    If dodbUpdate Then
       Unload Me
    End If
    
End Sub

Private Function dodbUpdate() As Boolean
Dim strCode As String
Dim strsql As String

        strCode = txtCustID
'        strsql = " Insert InTo tbl_Customer (T_CustCode,ho_custcode, " & _
'                         " T_CustName,T_Type,T_AreaCode,T_DeptCode," & _
'                         " T_CustAdd1,T_CustAdd2,T_Place,T_City,N_Pin,T_StateName,N_Phone1," & _
'                         " N_Fax,T_Cell,T_Pager,T_Email,T_ContactPerson1," & _
'                         " T_Landmark,T_LSTNO,T_CSTNO,T_Active_Or_Passive,T_sourceid , " & _
'                         " D_updateddate,T_usercontrolid,T_Activestatus ) VALUES (" & _
'                         " '" & strCode & "','" & lblHoCustomer.Tag & "','" & Trim(txtCustName) & "'," & _
'                         " '" & cmbCustType & "','" & lblCustArea.Tag & "','" & lblCustDept.Tag & "'," & _
'                         " '" & Trim(txtCustAdd1) & "','" & txtCustAdd2 & "','" & Trim(txtCustPlace) & "'," & _
'                         " '" & Trim(txtCustCity) & "','" & Trim(txtCustPIN) & "','" & Trim(txtCustState) & "'," & _
'                         " '" & Trim(txtCustTelNo) & "','" & Trim(txtCustFaxNo) & "', " & _
'                         " '" & Trim(txtCustCell) & "','" & Trim(txtCustPager) & "','" & Trim(txtCustEmail) & "'," & _
'                         " '" & Trim(txtContactPerson) & "','" & Trim(txtLandmark) & "'," & _
'                         " '" & Trim(txtLst) & "','" & Trim(txtCst) & "','A','" & lbllocation.Tag & "'," & _
'                         " " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " ," & _
'                         " '" & udtUserInfo.userId & "','0')"
        strsql = " Insert InTo tbl_Customer (T_CustCode,ho_custcode, " & _
                 " T_CustName,T_Type,T_AreaCode,T_DeptCode," & _
                 " T_CustAdd1,T_CustAdd2,T_Place,T_City,N_Pin,T_StateName,N_Phone1," & _
                 " N_Fax,T_Cell,T_Pager,T_Email,T_ContactPerson1," & _
                 " T_Landmark,T_LSTNO,T_CSTNO,T_Active_Or_Passive,T_sourceid , " & _
                 " D_updateddate,T_usercontrolid,T_Activestatus ) VALUES (" & _
                 " '" & strCode & "','" & lblHoCustomer.Tag & "','" & Trim(txtCustName) & "'," & _
                 " '" & cmbCustType & "','" & lblCustArea.Tag & "','" & lblCustDept.Tag & "'," & _
                 " '" & Trim(txtCustAdd1) & "','" & txtCustAdd2 & "','" & Trim(txtCustPlace) & "'," & _
                 " '" & Trim(txtCustCity) & "','" & Trim(txtCustPIN) & "','" & Trim(txtCustState) & "'," & _
                 " '" & Trim(txtCustTelNo) & "','" & Trim(txtCustFaxNo) & "', " & _
                 " '" & Trim(txtCustCell) & "','" & Trim(txtCustPager) & "','" & Trim(txtCustEmail) & "'," & _
                 " '" & Trim(txtContactPerson) & "','" & Trim(txtLandmark) & "'," & _
                 " '" & Trim(txtLst) & "','" & Trim(txtCst) & "','A','" & lbllocation.Tag & "'," & _
                 " " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " ," & _
                 " '" & udtUserInfo.userId & "','0')"
                 
                
        If doSqlInsert(strsql) Then
           Call doMsgDisplay("ASSL2023")
           dodbUpdate = True
        Else
           Call doMsgDisplay("ASSL2016")
           dodbUpdate = False
        End If

End Function

Private Sub Form_Load()
    Call doFormSettings(Me)
    Call doLoadCustType
    Call doEnable(True)
    Call doClear(Me)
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
      
    Call frmLstVew.dolvwcommonadd(strsql, "Parent Customer List", Replace(Trim(txtParGrp), "'", "''"), blnFlag)
    txtParGrp = strSelName
    txtParGrp.Tag = strSelCode
End Function
'Private Sub lstCommon_Click()
'    txtName = lstCommon.SelectedItem
'End Sub

Private Sub lstCommon_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
   ' When a ColumnHeader object is clicked, the ListView control is
   ' sorted by the subitems of that column.
   ' Set the SortKey to the Index of the ColumnHeader - 1
   lstCommon.SortKey = ColumnHeader.Index - 1
   ' Set Sorted to True to sort the list.
   lstCommon.Sorted = True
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

Private Sub txtName_Validate(Cancel As Boolean)
'    If isExists("tbl_CustName", "T_CustName", Trim(txtName), " AND T_CustCode<> '" & Trim(txtCode) & "'", True) Then Cancel = True
End Sub

Private Sub txtParentGrp_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtParGrp_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtParGrp_Validate(Cancel As Boolean)
    If Trim(txtParGrp) <> "" Then Call doSelParGroup(False)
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
Private Function doSellocation(blnFlag As Boolean)
Dim strsql As String
    strsql = " Select T_AName,T_sourceid FROM tbl_Area Order By T_AName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Location List", Replace(Trim(txtLocation), "'", "''"), blnFlag)
    txtLocation = strSelName
    lbllocation.Tag = strSelCode
        
End Function

