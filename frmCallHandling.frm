VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmCallHandling 
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   7380
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   13515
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
   ScaleHeight     =   7380
   ScaleWidth      =   13515
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraCall 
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
      TabIndex        =   76
      Top             =   0
      Visible         =   0   'False
      Width           =   12615
      Begin VB.CommandButton cmdCancel 
         Appearance      =   0  'Flat
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   300
         Left            =   10560
         Style           =   1  'Graphical
         TabIndex        =   61
         Top             =   6660
         Width           =   1000
      End
      Begin VB.CommandButton cmdOk 
         Caption         =   "Ok"
         Height          =   300
         Left            =   9480
         Style           =   1  'Graphical
         TabIndex        =   60
         Top             =   6660
         Width           =   1000
      End
      Begin TabDlg.SSTab SSTCall 
         Height          =   6135
         Left            =   240
         TabIndex        =   77
         Top             =   480
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   10821
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         TabCaption(0)   =   "Call Registration"
         TabPicture(0)   =   "frmCallHandling.frx":0000
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "fraMain"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "fraMcDtl"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).ControlCount=   2
         TabCaption(1)   =   "Call Details"
         TabPicture(1)   =   "frmCallHandling.frx":001C
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Shape3"
         Tab(1).Control(1)=   "Shape9"
         Tab(1).Control(2)=   "msfDisplayDtl"
         Tab(1).Control(3)=   "fraAssistance"
         Tab(1).Control(4)=   "fraDetails"
         Tab(1).Control(5)=   "mnvAttdate"
         Tab(1).Control(6)=   "mnvCompDate"
         Tab(1).ControlCount=   7
         Begin VB.Frame fraMcDtl 
            BorderStyle     =   0  'None
            Height          =   5295
            Left            =   240
            TabIndex        =   100
            Top             =   600
            Visible         =   0   'False
            Width           =   11055
            Begin VB.CommandButton cmdFlexCancel 
               Appearance      =   0  'Flat
               Caption         =   "Cancel"
               CausesValidation=   0   'False
               Height          =   300
               Left            =   9960
               Style           =   1  'Graphical
               TabIndex        =   104
               Top             =   4920
               Width           =   1000
            End
            Begin VB.TextBox txtSearchArea 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   8060
               MaxLength       =   50
               TabIndex        =   102
               Tag             =   "Customer Name"
               ToolTipText     =   "Maximum Length 50"
               Top             =   120
               Width           =   3000
            End
            Begin MSFlexGridLib.MSFlexGrid msfMcDtl 
               Height          =   3975
               Left            =   120
               TabIndex        =   101
               Top             =   600
               Width           =   10815
               _ExtentX        =   19076
               _ExtentY        =   7011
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
            Begin VB.Label Label61 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "Search by Area"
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
               Left            =   6330
               TabIndex        =   103
               Top             =   180
               Width           =   1515
            End
            Begin VB.Shape Shape11 
               BorderColor     =   &H00008000&
               BorderWidth     =   2
               Height          =   4305
               Left            =   15
               Top             =   480
               Width           =   11040
            End
         End
         Begin VB.Frame fraMain 
            BorderStyle     =   0  'None
            Height          =   5655
            Left            =   120
            TabIndex        =   112
            Top             =   360
            Width           =   11295
            Begin VB.TextBox txtPhone 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   4440
               MaxLength       =   25
               TabIndex        =   37
               Top             =   4620
               Width           =   1935
            End
            Begin VB.TextBox txtContactPerson 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1080
               MaxLength       =   50
               TabIndex        =   36
               Top             =   4620
               Width           =   2415
            End
            Begin MSComCtl2.MonthView mnvAllotted 
               Height          =   2370
               Left            =   4440
               TabIndex        =   113
               Top             =   1920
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
               StartOfWeek     =   74121217
               CurrentDate     =   37605
            End
            Begin VB.ComboBox cboStatus 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1080
               Style           =   2  'Dropdown List
               TabIndex        =   34
               Tag             =   "Status"
               Top             =   4320
               Width           =   2415
            End
            Begin VB.TextBox txtProdType 
               Appearance      =   0  'Flat
               Height          =   285
               Index           =   0
               Left            =   4440
               MaxLength       =   50
               TabIndex        =   21
               Tag             =   "Product Type"
               Top             =   2115
               Width           =   1680
            End
            Begin VB.TextBox txtAllottedOn 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1080
               MaxLength       =   50
               TabIndex        =   32
               Tag             =   "Allotted Date"
               Top             =   4020
               Width           =   2160
            End
            Begin VB.TextBox txtSearch 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   8280
               MaxLength       =   50
               TabIndex        =   6
               Tag             =   "Customer Name"
               ToolTipText     =   "Maximum Length 50"
               Top             =   240
               Width           =   2880
            End
            Begin VB.ComboBox cboProdCat 
               Appearance      =   0  'Flat
               Height          =   315
               Index           =   0
               Left            =   4440
               Style           =   2  'Dropdown List
               TabIndex        =   19
               Tag             =   "Product Category"
               Top             =   1800
               Width           =   1935
            End
            Begin VB.TextBox txtEngineer 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1080
               MaxLength       =   50
               TabIndex        =   30
               Tag             =   "Engineer Name"
               Top             =   3690
               Width           =   2160
            End
            Begin VB.TextBox txtProblem 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1080
               MaxLength       =   50
               TabIndex        =   26
               Tag             =   "Problem"
               Top             =   3030
               Width           =   2160
            End
            Begin VB.TextBox txtCancelReason 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1560
               TabIndex        =   40
               Top             =   5235
               Width           =   3735
            End
            Begin VB.CheckBox chkReopen 
               Caption         =   "ReOpen"
               Height          =   195
               Left            =   5520
               TabIndex        =   117
               Top             =   5280
               Width           =   1095
            End
            Begin VB.CheckBox chkCancel 
               Caption         =   "Cancellation"
               Height          =   255
               Left            =   120
               TabIndex        =   116
               Top             =   5250
               Width           =   1455
            End
            Begin VB.CommandButton cmdInsert 
               Caption         =   "Insert"
               Height          =   285
               Left            =   5355
               Style           =   1  'Graphical
               TabIndex        =   115
               Top             =   915
               Width           =   960
            End
            Begin VB.TextBox txtDesc 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1080
               MaxLength       =   50
               TabIndex        =   28
               Top             =   3360
               Width           =   2415
            End
            Begin VB.TextBox txtAddress 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1080
               MaxLength       =   50
               TabIndex        =   18
               Tag             =   "Customer Address"
               Top             =   1815
               Width           =   2400
            End
            Begin VB.TextBox txtInstDept 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1080
               Locked          =   -1  'True
               MaxLength       =   50
               TabIndex        =   16
               Tag             =   "Customer Name"
               Top             =   1515
               Width           =   2400
            End
            Begin VB.TextBox txtInstArea 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   4440
               Locked          =   -1  'True
               MaxLength       =   50
               TabIndex        =   17
               Tag             =   "Customer Name"
               Top             =   1515
               Width           =   1920
            End
            Begin VB.ComboBox cboPriority 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   4440
               Style           =   2  'Dropdown List
               TabIndex        =   31
               Top             =   3675
               Width           =   1935
            End
            Begin VB.TextBox txtConfig 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1080
               TabIndex        =   24
               Top             =   2715
               Width           =   2415
            End
            Begin VB.TextBox txtQty 
               Appearance      =   0  'Flat
               ForeColor       =   &H00FF0000&
               Height          =   285
               Left            =   4440
               TabIndex        =   23
               Top             =   2415
               Width           =   1935
            End
            Begin VB.TextBox txtMake 
               Appearance      =   0  'Flat
               Height          =   285
               Index           =   0
               Left            =   1080
               MaxLength       =   50
               TabIndex        =   20
               Tag             =   "Make"
               Top             =   2115
               Width           =   2160
            End
            Begin VB.TextBox txtModel 
               Appearance      =   0  'Flat
               Height          =   285
               Index           =   0
               Left            =   1080
               MaxLength       =   50
               TabIndex        =   22
               Tag             =   "Model"
               Top             =   2415
               Width           =   2130
            End
            Begin VB.TextBox txtRemarks 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1080
               MaxLength       =   50
               TabIndex        =   38
               Top             =   4920
               Width           =   2415
            End
            Begin VB.ComboBox cboCallType 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1080
               Style           =   2  'Dropdown List
               TabIndex        =   9
               Top             =   240
               Width           =   2175
            End
            Begin VB.TextBox txtCallNo 
               Appearance      =   0  'Flat
               Enabled         =   0   'False
               Height          =   285
               Left            =   4440
               MaxLength       =   11
               TabIndex        =   10
               Top             =   255
               Width           =   1905
            End
            Begin VB.TextBox txtCustomerName 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1080
               MaxLength       =   50
               TabIndex        =   13
               Tag             =   "Customer Name"
               Top             =   915
               Width           =   3960
            End
            Begin VB.TextBox txtDept 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1080
               MaxLength       =   50
               TabIndex        =   14
               Tag             =   "Customer Name"
               Top             =   1215
               Width           =   2400
            End
            Begin VB.TextBox txtAreaName 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   4440
               MaxLength       =   50
               TabIndex        =   15
               Tag             =   "Customer Name"
               Top             =   1215
               Width           =   1920
            End
            Begin VB.TextBox txtSlaRemarks 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   4440
               TabIndex        =   39
               Top             =   4920
               Width           =   1935
            End
            Begin VB.ComboBox cboCity 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   4440
               Style           =   2  'Dropdown List
               TabIndex        =   27
               Tag             =   "City Flag"
               Top             =   3000
               Width           =   1935
            End
            Begin VB.ComboBox cboSLAType 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   4440
               Style           =   2  'Dropdown List
               TabIndex        =   35
               Tag             =   "SLA Type"
               Top             =   4320
               Width           =   1935
            End
            Begin VB.TextBox txtSerType 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   4440
               MaxLength       =   50
               TabIndex        =   29
               Tag             =   "Customer Name"
               Top             =   3360
               Width           =   1680
            End
            Begin VB.TextBox txtMacNo 
               Appearance      =   0  'Flat
               ForeColor       =   &H00FF0000&
               Height          =   285
               Left            =   4440
               TabIndex        =   25
               Top             =   2715
               Width           =   1935
            End
            Begin VB.CommandButton cmdAllotedOn 
               Caption         =   "...."
               Height          =   285
               Left            =   3240
               TabIndex        =   114
               Top             =   4020
               Width           =   255
            End
            Begin MSComCtl2.DTPicker dtpCallDate 
               Height          =   285
               Left            =   1080
               TabIndex        =   11
               Top             =   600
               Width           =   2175
               _ExtentX        =   3836
               _ExtentY        =   503
               _Version        =   393216
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Verdana"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               CustomFormat    =   "dd/MMM/yy"
               Format          =   74121219
               CurrentDate     =   36928
            End
            Begin MSComCtl2.DTPicker dtpAllotedTime 
               Height          =   285
               Left            =   4440
               TabIndex        =   33
               Top             =   4020
               Width           =   1935
               _ExtentX        =   3413
               _ExtentY        =   503
               _Version        =   393216
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   74121218
               CurrentDate     =   36928.25
            End
            Begin MSComCtl2.DTPicker dtpCallTime 
               Height          =   285
               Left            =   4440
               TabIndex        =   12
               Top             =   600
               Width           =   1935
               _ExtentX        =   3413
               _ExtentY        =   503
               _Version        =   393216
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Verdana"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   74121218
               CurrentDate     =   36928.2916666667
            End
            Begin MSComctlLib.ListView lstCommon 
               Height          =   4575
               Left            =   6480
               TabIndex        =   7
               Top             =   600
               Width           =   4695
               _ExtentX        =   8281
               _ExtentY        =   8070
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
            Begin VB.Label Label28 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Phone No"
               Height          =   195
               Left            =   3600
               TabIndex        =   165
               Top             =   4665
               Width           =   810
            End
            Begin VB.Label Label24 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Con Person"
               Height          =   195
               Left            =   120
               TabIndex        =   164
               Top             =   4665
               Width           =   990
            End
            Begin VB.Shape Shape2 
               BorderColor     =   &H00008000&
               BorderWidth     =   2
               Height          =   5505
               Left            =   15
               Top             =   120
               Width           =   11265
            End
            Begin VB.Label Label1 
               Caption         =   "Response && Resolution time"
               Height          =   255
               Left            =   6600
               TabIndex        =   150
               Top             =   5280
               Width           =   2415
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "M/C No"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3600
               TabIndex        =   149
               Top             =   2760
               Width           =   630
            End
            Begin VB.Label Label60 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Ser. Type"
               Height          =   195
               Left            =   3600
               TabIndex        =   148
               Top             =   3405
               Width           =   840
            End
            Begin VB.Image imgHelpPrdType 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Index           =   0
               Left            =   6105
               Stretch         =   -1  'True
               Top             =   2115
               Width           =   255
            End
            Begin VB.Label Label59 
               BackStyle       =   0  'Transparent
               Caption         =   "ProdType"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   3600
               TabIndex        =   147
               Top             =   2130
               Width           =   855
            End
            Begin VB.Label Label58 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Category"
               Height          =   195
               Left            =   3600
               TabIndex        =   146
               Top             =   1860
               Width           =   795
            End
            Begin VB.Image imgHelpEngineer 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   3225
               Stretch         =   -1  'True
               Top             =   3690
               Width           =   255
            End
            Begin VB.Image imgHelpProblem 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   3225
               Stretch         =   -1  'True
               Top             =   3030
               Width           =   255
            End
            Begin VB.Label Label56 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "City"
               Height          =   195
               Left            =   3600
               TabIndex        =   145
               Top             =   3060
               Width           =   345
            End
            Begin VB.Label Label43 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "Customer Details"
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
               Left            =   6450
               TabIndex        =   144
               Top             =   300
               Width           =   1695
            End
            Begin VB.Label Label41 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "SLA Type"
               Height          =   195
               Left            =   3600
               TabIndex        =   143
               Top             =   4365
               Width           =   810
            End
            Begin VB.Label Label40 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Prob. Desc"
               Height          =   195
               Left            =   120
               TabIndex        =   142
               Top             =   3405
               Width           =   930
            End
            Begin VB.Label Label39 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Time"
               Height          =   195
               Left            =   3600
               TabIndex        =   141
               Top             =   645
               Width           =   420
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Call Date"
               Height          =   195
               Left            =   120
               TabIndex        =   140
               Top             =   645
               Width           =   795
            End
            Begin VB.Label Label38 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Status"
               Height          =   195
               Left            =   120
               TabIndex        =   139
               Top             =   4365
               Width           =   540
            End
            Begin VB.Label lblProblem 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Problem"
               Height          =   195
               Left            =   120
               TabIndex        =   138
               Top             =   3075
               Width           =   705
            End
            Begin VB.Label lblCaptionCustomer 
               AutoSize        =   -1  'True
               Caption         =   "Address"
               ForeColor       =   &H80000007&
               Height          =   195
               Index           =   4
               Left            =   120
               TabIndex        =   137
               Top             =   1860
               Width           =   690
            End
            Begin VB.Label lblCaptionCustomer 
               AutoSize        =   -1  'True
               Caption         =   "Inst. Dept."
               ForeColor       =   &H80000007&
               Height          =   195
               Index           =   3
               Left            =   120
               TabIndex        =   136
               Top             =   1560
               Width           =   915
            End
            Begin VB.Label lblCaptionCustomer 
               AutoSize        =   -1  'True
               Caption         =   "Area"
               ForeColor       =   &H80000007&
               Height          =   195
               Index           =   2
               Left            =   3600
               TabIndex        =   135
               Top             =   1560
               Width           =   405
            End
            Begin VB.Label Label9 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Priority"
               Height          =   195
               Left            =   3600
               TabIndex        =   134
               Top             =   3735
               Width           =   615
            End
            Begin VB.Label Label8 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Model"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   120
               TabIndex        =   133
               Top             =   2460
               Width           =   495
            End
            Begin VB.Label Label4 
               BackStyle       =   0  'Transparent
               Caption         =   "Make"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   120
               TabIndex        =   132
               Top             =   2130
               Width           =   495
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Qty"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3600
               TabIndex        =   131
               Top             =   2460
               Width           =   300
            End
            Begin VB.Image imgHelpMake 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Index           =   0
               Left            =   3225
               Stretch         =   -1  'True
               Top             =   2115
               Width           =   255
            End
            Begin VB.Image imgHelpModel 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Index           =   0
               Left            =   3210
               Stretch         =   -1  'True
               Top             =   2415
               Width           =   255
            End
            Begin VB.Image imgHelpCustomer 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   5025
               Stretch         =   -1  'True
               Top             =   915
               Width           =   255
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Remarks"
               Height          =   195
               Left            =   120
               TabIndex        =   130
               Top             =   4965
               Width           =   870
            End
            Begin VB.Label Label21 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Call Type"
               Height          =   195
               Left            =   120
               TabIndex        =   129
               Top             =   300
               Width           =   810
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Config"
               Height          =   195
               Left            =   120
               TabIndex        =   128
               Top             =   2760
               Width           =   555
            End
            Begin VB.Label Label42 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Alloted on"
               Height          =   195
               Left            =   120
               TabIndex        =   127
               Top             =   4065
               Width           =   855
            End
            Begin VB.Label Label15 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Call No"
               Height          =   195
               Left            =   3600
               TabIndex        =   126
               Top             =   300
               Width           =   615
            End
            Begin VB.Label lblCustName 
               AutoSize        =   -1  'True
               Caption         =   "Customer"
               ForeColor       =   &H80000007&
               Height          =   195
               Left            =   120
               TabIndex        =   125
               Top             =   960
               Width           =   840
            End
            Begin VB.Label lblDept 
               AutoSize        =   -1  'True
               Caption         =   "Dept./Br."
               ForeColor       =   &H80000007&
               Height          =   195
               Left            =   120
               TabIndex        =   124
               Top             =   1260
               Width           =   795
            End
            Begin VB.Label lblArea 
               AutoSize        =   -1  'True
               Caption         =   "Area"
               ForeColor       =   &H80000007&
               Height          =   195
               Left            =   3600
               TabIndex        =   123
               Top             =   1260
               Width           =   405
            End
            Begin VB.Label lblEngineer 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Engineer"
               Height          =   195
               Left            =   120
               TabIndex        =   122
               Top             =   3735
               Width           =   750
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "SLA Dtls."
               Height          =   195
               Left            =   3600
               TabIndex        =   121
               Top             =   4965
               Width           =   780
            End
            Begin VB.Label Label25 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Time"
               Height          =   195
               Left            =   3600
               TabIndex        =   120
               Top             =   4065
               Width           =   420
            End
            Begin VB.Image imgHelpSerType 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   6120
               Stretch         =   -1  'True
               Top             =   3360
               Width           =   255
            End
            Begin VB.Label lblResolution 
               ForeColor       =   &H00C00000&
               Height          =   255
               Left            =   9840
               TabIndex        =   119
               Top             =   5280
               Width           =   375
            End
            Begin VB.Label lblResponse 
               ForeColor       =   &H00C00000&
               Height          =   255
               Left            =   9240
               TabIndex        =   118
               Top             =   5280
               Width           =   375
            End
         End
         Begin MSComCtl2.MonthView mnvCompDate 
            Height          =   2370
            Left            =   -68280
            TabIndex        =   111
            Top             =   840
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
            StartOfWeek     =   74121217
            CurrentDate     =   37605
         End
         Begin MSComCtl2.MonthView mnvAttdate 
            Height          =   2370
            Left            =   -71640
            TabIndex        =   110
            Top             =   810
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
            StartOfWeek     =   74121217
            CurrentDate     =   37605
         End
         Begin VB.Frame fraDetails 
            BorderStyle     =   0  'None
            Height          =   2625
            Left            =   -68325
            TabIndex        =   94
            Top             =   600
            Width           =   4695
            Begin VB.ComboBox cboRepair 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1200
               Style           =   2  'Dropdown List
               TabIndex        =   166
               Tag             =   "Replace Flag"
               Top             =   860
               Width           =   1335
            End
            Begin VB.TextBox txtCompleted 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1200
               MaxLength       =   50
               TabIndex        =   58
               Tag             =   "Completed Date"
               Top             =   1920
               Width           =   1080
            End
            Begin VB.CommandButton cmdComDate 
               Caption         =   "...."
               Height          =   285
               Left            =   2280
               TabIndex        =   155
               Top             =   1920
               Width           =   255
            End
            Begin VB.ComboBox cboReplacegiven 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1200
               Style           =   2  'Dropdown List
               TabIndex        =   55
               Tag             =   "Replace Flag"
               Top             =   1245
               Width           =   1335
            End
            Begin VB.TextBox txtReplaceConfig 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1200
               TabIndex        =   57
               Tag             =   "Replaced Configuration"
               Top             =   1605
               Width           =   3375
            End
            Begin MSComCtl2.DTPicker DTPStandbydt 
               Height          =   315
               Left            =   3120
               TabIndex        =   53
               Top             =   165
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   556
               _Version        =   393216
               Format          =   74121217
               CurrentDate     =   37644
            End
            Begin VB.TextBox txtPrdCat 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   12480
               MaxLength       =   50
               TabIndex        =   97
               Tag             =   "Customer Name"
               ToolTipText     =   "Maximum Length 50"
               Top             =   720
               Width           =   1560
            End
            Begin VB.TextBox txtStandByConfig 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1200
               TabIndex        =   54
               Tag             =   "Stand By Configuration"
               Top             =   550
               Width           =   3375
            End
            Begin VB.ComboBox cboStandbyDtl 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1200
               Style           =   2  'Dropdown List
               TabIndex        =   52
               Tag             =   "Stand By"
               Top             =   195
               Width           =   1335
            End
            Begin MSComCtl2.DTPicker DTPReplaceDt 
               Height          =   315
               Left            =   3120
               TabIndex        =   56
               Top             =   1245
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   556
               _Version        =   393216
               Format          =   74121217
               CurrentDate     =   37644
            End
            Begin MSComCtl2.DTPicker dtpCallCompletedTime 
               Height          =   285
               Left            =   3120
               TabIndex        =   59
               Top             =   1920
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   503
               _Version        =   393216
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   74121218
               CurrentDate     =   36928
            End
            Begin MSComCtl2.DTPicker dtpRepair 
               Height          =   315
               Left            =   3120
               TabIndex        =   167
               Top             =   860
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   556
               _Version        =   393216
               Format          =   74121217
               CurrentDate     =   37644
            End
            Begin VB.Label Label30 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Repair"
               Height          =   195
               Left            =   120
               TabIndex        =   169
               Top             =   915
               Width           =   555
            End
            Begin VB.Label Label29 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Date"
               Height          =   195
               Left            =   2640
               TabIndex        =   168
               Top             =   920
               Width           =   405
            End
            Begin VB.Label Label53 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Time"
               Height          =   195
               Left            =   2640
               TabIndex        =   157
               Top             =   1965
               Width           =   420
            End
            Begin VB.Label Label54 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Call Compl."
               Height          =   195
               Left            =   120
               TabIndex        =   156
               Top             =   1965
               Width           =   1005
            End
            Begin VB.Label Label17 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Date"
               Height          =   195
               Left            =   2640
               TabIndex        =   154
               Top             =   1305
               Width           =   405
            End
            Begin VB.Label Label34 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Replace"
               Height          =   195
               Left            =   120
               TabIndex        =   153
               Top             =   1305
               Width           =   675
            End
            Begin VB.Label Label35 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Config"
               Height          =   195
               Left            =   120
               TabIndex        =   152
               Top             =   1650
               Width           =   555
            End
            Begin VB.Label Label13 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Date"
               Height          =   195
               Left            =   2640
               TabIndex        =   151
               Top             =   255
               Width           =   405
            End
            Begin VB.Image imgHelpPrdCat 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Left            =   14025
               Stretch         =   -1  'True
               Top             =   720
               Width           =   255
            End
            Begin VB.Label Label27 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Product Cat"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   11160
               TabIndex        =   98
               Top             =   765
               Width           =   1005
            End
            Begin VB.Label Label22 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Stand By"
               Height          =   195
               Left            =   120
               TabIndex        =   96
               Top             =   255
               Width           =   780
            End
            Begin VB.Label Label26 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Config"
               Height          =   195
               Left            =   120
               TabIndex        =   95
               Top             =   600
               Width           =   555
            End
            Begin VB.Shape Shape5 
               BorderColor     =   &H00008000&
               BorderWidth     =   2
               Height          =   2415
               Left            =   60
               Top             =   120
               Width           =   4575
            End
         End
         Begin VB.Frame fraAssistance 
            BorderStyle     =   0  'None
            Height          =   2535
            Left            =   -74800
            TabIndex        =   85
            Top             =   600
            Width           =   6495
            Begin VB.TextBox txtEngRemarks 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1440
               TabIndex        =   51
               Top             =   2160
               Width           =   4935
            End
            Begin VB.TextBox txtOrder 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1440
               TabIndex        =   50
               Top             =   1840
               Width           =   4935
            End
            Begin VB.TextBox txtPendingConfig 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1440
               TabIndex        =   49
               Tag             =   "Configuration"
               Top             =   1520
               Width           =   4935
            End
            Begin VB.CommandButton cmdAttDate 
               Caption         =   "...."
               Height          =   285
               Left            =   2880
               TabIndex        =   105
               Top             =   200
               Width           =   255
            End
            Begin VB.TextBox txtAttDate 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1440
               MaxLength       =   50
               TabIndex        =   41
               Tag             =   "Attended Date"
               Top             =   200
               Width           =   1440
            End
            Begin VB.TextBox txtEngName 
               Appearance      =   0  'Flat
               Height          =   285
               Index           =   0
               Left            =   4440
               MaxLength       =   50
               TabIndex        =   44
               Tag             =   "Engineer Name"
               Top             =   530
               Width           =   1680
            End
            Begin VB.TextBox txtEngArea 
               Appearance      =   0  'Flat
               Height          =   285
               Index           =   0
               Left            =   1440
               MaxLength       =   50
               TabIndex        =   43
               Tag             =   "Engineer Area"
               Top             =   530
               Width           =   1440
            End
            Begin VB.TextBox txtCallSlipNo 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   1440
               MaxLength       =   50
               TabIndex        =   45
               Tag             =   "Call Slip No"
               Top             =   840
               Width           =   1695
            End
            Begin VB.ComboBox cboCallStatus 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   1440
               Style           =   2  'Dropdown List
               TabIndex        =   47
               Tag             =   "Call Status"
               Top             =   1160
               Width           =   1695
            End
            Begin VB.ComboBox cboPendingReason 
               Appearance      =   0  'Flat
               Height          =   315
               Left            =   4440
               Style           =   2  'Dropdown List
               TabIndex        =   48
               Tag             =   "Pending Reason"
               Top             =   1160
               Width           =   1935
            End
            Begin VB.TextBox txtActionTaken 
               Appearance      =   0  'Flat
               Height          =   285
               Left            =   4440
               MaxLength       =   50
               TabIndex        =   46
               Tag             =   "Action Taken"
               Top             =   840
               Width           =   1935
            End
            Begin MSComCtl2.DTPicker dtpAttendedTime 
               Height          =   285
               Left            =   4440
               TabIndex        =   42
               Top             =   195
               Width           =   1935
               _ExtentX        =   3413
               _ExtentY        =   503
               _Version        =   393216
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   74121218
               CurrentDate     =   36928
            End
            Begin VB.Label Label23 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Remarks"
               Height          =   195
               Left            =   120
               TabIndex        =   160
               Top             =   2205
               Width           =   765
            End
            Begin VB.Label Label20 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Order No(s)"
               Height          =   195
               Left            =   120
               TabIndex        =   159
               Top             =   1890
               Width           =   1020
            End
            Begin VB.Label Label49 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Config"
               Height          =   195
               Left            =   120
               TabIndex        =   158
               Top             =   1560
               Width           =   555
            End
            Begin VB.Image imgHelpEngName 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Index           =   0
               Left            =   6105
               Stretch         =   -1  'True
               Top             =   525
               Width           =   255
            End
            Begin VB.Image imgHelpEngArea 
               Appearance      =   0  'Flat
               BorderStyle     =   1  'Fixed Single
               Height          =   285
               Index           =   0
               Left            =   2880
               Stretch         =   -1  'True
               Top             =   525
               Width           =   255
            End
            Begin VB.Label Label19 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Call Slip No"
               Height          =   195
               Left            =   120
               TabIndex        =   93
               Top             =   885
               Width           =   990
            End
            Begin VB.Label Label18 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Call Status"
               Height          =   195
               Left            =   120
               TabIndex        =   92
               Top             =   1215
               Width           =   930
            End
            Begin VB.Label Label16 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Pend Reason"
               Height          =   195
               Left            =   3240
               TabIndex        =   91
               Top             =   1215
               Width           =   1110
            End
            Begin VB.Label Label14 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Action Taken"
               Height          =   195
               Left            =   3240
               TabIndex        =   90
               Top             =   885
               Width           =   1110
            End
            Begin VB.Label lblAllotEng 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Engineer"
               Height          =   195
               Index           =   0
               Left            =   3240
               TabIndex        =   89
               Top             =   570
               Width           =   750
            End
            Begin VB.Label lblEngArea 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Engineer Area"
               Height          =   195
               Index           =   0
               Left            =   120
               TabIndex        =   88
               Top             =   570
               Width           =   1215
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Attended Date"
               Height          =   195
               Left            =   120
               TabIndex        =   87
               Top             =   240
               Width           =   1230
            End
            Begin VB.Label Label10 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Time"
               Height          =   195
               Left            =   3240
               TabIndex        =   86
               Top             =   240
               Width           =   420
            End
            Begin VB.Shape Shape4 
               BorderColor     =   &H00008000&
               BorderWidth     =   2
               Height          =   2420
               Left            =   60
               Top             =   120
               Width           =   6375
            End
         End
         Begin MSFlexGridLib.MSFlexGrid msfDisplayDtl 
            Height          =   2415
            Left            =   -74640
            TabIndex        =   161
            Top             =   3360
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
            Left            =   -74760
            Top             =   3240
            Width           =   11055
         End
         Begin VB.Shape Shape3 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   5505
            Left            =   -74880
            Top             =   480
            Width           =   11295
         End
      End
      Begin VB.Label lblheading 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000004&
         Caption         =   "CALL HANDLING"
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
         Left            =   4830
         TabIndex        =   81
         Top             =   180
         Width           =   1545
      End
      Begin VB.Label lblReq 
         AutoSize        =   -1  'True
         Caption         =   "Required"
         Height          =   195
         Index           =   0
         Left            =   480
         TabIndex        =   80
         Top             =   6720
         Width           =   765
      End
      Begin VB.Label lblCustomer 
         AutoSize        =   -1  'True
         Caption         =   "Enquiry ID"
         Height          =   195
         Index           =   0
         Left            =   2880
         TabIndex        =   79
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
         TabIndex        =   78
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
      Height          =   6975
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12015
      Begin VB.OptionButton optFilter 
         Caption         =   "Tobe Allotted"
         Height          =   195
         Index           =   4
         Left            =   2040
         TabIndex        =   162
         Top             =   1800
         Width           =   1455
      End
      Begin VB.OptionButton optFilter 
         Caption         =   "Cancelled"
         Height          =   255
         Index           =   2
         Left            =   7080
         TabIndex        =   99
         Top             =   1800
         Width           =   1215
      End
      Begin VB.OptionButton optFilter 
         Caption         =   "Partially Closed"
         Height          =   195
         Index           =   3
         Left            =   9600
         TabIndex        =   84
         Top             =   1830
         Width           =   1695
      End
      Begin VB.OptionButton optFilter 
         Caption         =   "Completed"
         Height          =   255
         Index           =   1
         Left            =   4680
         TabIndex        =   83
         Top             =   1800
         Width           =   1335
      End
      Begin VB.OptionButton optFilter 
         Caption         =   "Pending"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   82
         Top             =   1800
         Value           =   -1  'True
         Width           =   975
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "View"
         Height          =   255
         Index           =   3
         Left            =   6585
         Style           =   1  'Graphical
         TabIndex        =   72
         Top             =   1440
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Close"
         Height          =   255
         Index           =   5
         Left            =   10845
         Style           =   1  'Graphical
         TabIndex        =   71
         Top             =   1440
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Print"
         Enabled         =   0   'False
         Height          =   255
         Index           =   4
         Left            =   8775
         Style           =   1  'Graphical
         TabIndex        =   70
         Top             =   1440
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Delete"
         Height          =   255
         Index           =   2
         Left            =   4380
         Style           =   1  'Graphical
         TabIndex        =   69
         Top             =   1440
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Modify"
         Height          =   255
         Index           =   1
         Left            =   2310
         Style           =   1  'Graphical
         TabIndex        =   68
         Top             =   1440
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Insert"
         Height          =   255
         Index           =   0
         Left            =   120
         Style           =   1  'Graphical
         TabIndex        =   67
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
         TabIndex        =   1
         Top             =   375
         Width           =   11655
         Begin VB.TextBox txtCustomer 
            Appearance      =   0  'Flat
            Height          =   285
            Index           =   0
            Left            =   120
            TabIndex        =   62
            Top             =   480
            Width           =   2535
         End
         Begin VB.TextBox txtCustomer 
            Appearance      =   0  'Flat
            Height          =   285
            Index           =   1
            Left            =   2760
            TabIndex        =   8
            Top             =   480
            Width           =   2655
         End
         Begin VB.TextBox txtCustomer 
            Appearance      =   0  'Flat
            Height          =   285
            Index           =   2
            Left            =   5505
            TabIndex        =   5
            Top             =   480
            Width           =   2415
         End
         Begin VB.CommandButton cmdGo 
            Caption         =   "Reset"
            Height          =   285
            Index           =   1
            Left            =   10560
            Style           =   1  'Graphical
            TabIndex        =   4
            Top             =   480
            Width           =   1000
         End
         Begin VB.CommandButton cmdGo 
            Caption         =   "Start"
            Height          =   285
            Index           =   0
            Left            =   10560
            Style           =   1  'Graphical
            TabIndex        =   3
            Top             =   150
            Width           =   1000
         End
         Begin VB.TextBox txtCustomer 
            Appearance      =   0  'Flat
            Height          =   285
            Index           =   3
            Left            =   8070
            TabIndex        =   2
            Top             =   480
            Width           =   2385
         End
         Begin VB.Label lblCutomer 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Customer Name"
            Height          =   195
            Index           =   4
            Left            =   120
            TabIndex        =   66
            Top             =   240
            Width           =   1395
         End
         Begin VB.Label lblCutomer 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Call No"
            Height          =   195
            Index           =   5
            Left            =   2850
            TabIndex        =   65
            Top             =   240
            Width           =   615
         End
         Begin VB.Label lblCutomer 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Registered Date"
            Height          =   195
            Index           =   6
            Left            =   5625
            TabIndex        =   64
            Top             =   240
            Width           =   1380
         End
         Begin VB.Label lblCutomer 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Engineer"
            Height          =   195
            Index           =   7
            Left            =   8070
            TabIndex        =   63
            Top             =   240
            Width           =   750
         End
      End
      Begin MSComctlLib.ListView lvwCallHandling 
         Height          =   4815
         Left            =   120
         TabIndex        =   73
         Top             =   2160
         Width           =   11775
         _ExtentX        =   20770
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
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   9
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Text            =   "S#"
            Object.Width           =   883
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "Customer Name"
            Object.Width           =   3792
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "Customer Area"
            Object.Width           =   2646
         EndProperty
         BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   3
            Text            =   "Call Reg No"
            Object.Width           =   2381
         EndProperty
         BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   4
            Text            =   "Call Date"
            Object.Width           =   1940
         EndProperty
         BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   5
            Text            =   "Call Time"
            Object.Width           =   2293
         EndProperty
         BeginProperty ColumnHeader(7) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   6
            Text            =   "Engineer"
            Object.Width           =   2293
         EndProperty
         BeginProperty ColumnHeader(8) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   7
            Text            =   "Problem"
            Object.Width           =   2117
         EndProperty
         BeginProperty ColumnHeader(9) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   8
            Text            =   "Com Date"
            Object.Width           =   1940
         EndProperty
      End
      Begin VB.CommandButton cmdDesign 
         Enabled         =   0   'False
         Height          =   975
         Left            =   0
         TabIndex        =   74
         Top             =   360
         Width           =   11835
      End
      Begin VB.Label lblCount 
         Caption         =   "4"
         ForeColor       =   &H00C00000&
         Height          =   255
         Index           =   4
         Left            =   3840
         TabIndex        =   163
         Top             =   1800
         Width           =   495
      End
      Begin VB.Label lblCount 
         Caption         =   "3"
         ForeColor       =   &H00C00000&
         Height          =   255
         Index           =   3
         Left            =   11520
         TabIndex        =   109
         Top             =   1800
         Width           =   375
      End
      Begin VB.Label lblCount 
         Caption         =   "2"
         ForeColor       =   &H00C00000&
         Height          =   255
         Index           =   2
         Left            =   8520
         TabIndex        =   108
         Top             =   1800
         Width           =   615
      End
      Begin VB.Label lblCount 
         Caption         =   "1"
         ForeColor       =   &H00C00000&
         Height          =   255
         Index           =   1
         Left            =   6240
         TabIndex        =   107
         Top             =   1800
         Width           =   375
      End
      Begin VB.Label lblCount 
         Caption         =   "0"
         ForeColor       =   &H00C00000&
         Height          =   255
         Index           =   0
         Left            =   1320
         TabIndex        =   106
         Top             =   1800
         Width           =   735
      End
      Begin VB.Label lblFormHeading 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "CALL HANDLING"
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   0
         TabIndex        =   75
         Top             =   0
         Width           =   11835
      End
   End
End
Attribute VB_Name = "frmCallHandling"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Program for Call Handling Form
'Programmer    :    Joseph John
'Date Created  :    20-Dec-2002
      
Option Explicit

Dim strMode As String
Dim strArrCtrl() As String
Dim adrsRecord As New ADODB.Recordset
Dim blnReopen As Boolean

Private Sub cboCallStatus_Click()
    If cboCallStatus.ListIndex = 0 Then
       cboPendingReason.ListIndex = -1
       Call doClearDtls
       Call doEnableCompleted
    Else
       'If cboCallStatus.ListIndex = 1 Then
       txtPendingConfig = ""
       txtOrder = ""
       txtCompleted = ""
       txtReplaceConfig = ""
       Call doEnablePartial
    End If
End Sub

Private Function doEnableCompleted()
    
    cboStandbyDtl.Enabled = False
    DTPStandbydt.Enabled = False
    txtStandByConfig.Enabled = False
    txtPendingConfig.Enabled = False
    txtOrder.Enabled = False
    cboRepair.Enabled = True
    dtpRepair.Enabled = True
    cboReplacegiven.Enabled = True
    DTPReplaceDt.Enabled = True
    txtReplaceConfig.Enabled = True
    txtCompleted.Enabled = True
    cmdComDate.Enabled = True
    dtpCallCompletedTime.Enabled = True
    
End Function

Private Function doEnablePartial()
    
    txtPendingConfig.Enabled = False
    txtOrder.Enabled = False
    cboReplacegiven.Enabled = False
    cboRepair.Enabled = False
    dtpRepair.Enabled = False
    DTPReplaceDt.Enabled = False
    txtReplaceConfig.Enabled = False
    txtCompleted.Enabled = False
    cmdComDate.Enabled = False
    dtpCallCompletedTime.Enabled = False
    
    cboStandbyDtl.Enabled = True
    DTPStandbydt.Enabled = True
    txtStandByConfig.Enabled = True
    
End Function

Private Sub cboCallStatus_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then cboCallStatus.ListIndex = -1
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboCallType_Click()
    If cboCallType.ListIndex = 0 Then
       Call doEnable(True)
       Call doClearCntrl
       imgHelpCustomer.Enabled = False
    Else
       Call doEnable(False)
       Call doClearCntrl
       imgHelpCustomer.Enabled = True
    End If
    If cboCallType.ListIndex = 0 Then
       cboStatus.ListIndex = 4
       cboStatus.Enabled = False
    End If
    If cboCallType.ListIndex = 2 Then
       txtQty.Enabled = True
       imgHelpCustomer.Enabled = True
    Else
       txtQty.Enabled = False
       txtQty = ""
    End If
    
End Sub

Private Sub cboCallType_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboCity_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboPendingReason_Click()
    If cboCallStatus.ListIndex = 0 Or cboCallStatus.ListIndex = 1 Then cboPendingReason.ListIndex = -1
       
    If cboPendingReason.ListIndex = 0 Then
       Call doEbableSpare
       txtReplaceConfig = ""
       txtCompleted = ""
    Else
       Call doEnablePending
       txtReplaceConfig = ""
       txtCompleted = ""
       txtPendingConfig = ""
       txtOrder = ""
    End If
End Sub

Private Function doEbableSpare()

    cboReplacegiven.ListIndex = -1
    cboReplacegiven.Enabled = False
    txtReplaceConfig.Enabled = False
    DTPReplaceDt.Enabled = False
    txtCompleted.Enabled = False
    dtpCallCompletedTime.Enabled = False
    
    txtPendingConfig.Enabled = True
    txtOrder.Enabled = True
    
End Function

Private Function doClearDtls()
    txtStandByConfig = ""
    txtPendingConfig = ""
    txtOrder = ""
End Function

Private Function doEnablePending()
    cboReplacegiven.ListIndex = -1
    cboReplacegiven.Enabled = False
    txtReplaceConfig.Enabled = False
    DTPReplaceDt.Enabled = False
    txtCompleted.Enabled = False
    dtpCallCompletedTime.Enabled = False
    txtPendingConfig.Enabled = False
    txtOrder.Enabled = False
End Function

Private Sub cboPendingReason_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then cboPendingReason.ListIndex = -1
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboPriority_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboProdCat_Click(Index As Integer)
    If Index = 1 Then
       If cboStandbyDtl.ListIndex = -1 Then cboProdCat(Index).ListIndex = -1
       If cboStandbyDtl.ListIndex = 1 Then cboProdCat(Index).ListIndex = -1
    ElseIf Index = 2 Then
       If cboReplacegiven.ListIndex = 1 Then cboProdCat(Index).ListIndex = -1
    End If
    
    txtProdType(Index) = ""
    txtModel(Index) = ""
End Sub

Private Sub cboProdCat_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboReplacegiven_Click()
    If cboReplacegiven.ListIndex = 1 Then
'       cboProdCat(2).ListIndex = -1
'       txtProdType(2) = ""
'       txtMake(2) = ""
'       txtModel(2) = ""
'       txtReplaceConfig = ""
    End If
End Sub

Private Sub cboReplacegiven_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       cboReplacegiven.ListIndex = -1
'      cboProdCat(2).ListIndex = -1
    End If
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboSlaType_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboStandbyDtl_Click()
    If cboStandbyDtl.ListIndex = 1 Then txtStandByConfig = ""
End Sub

Private Sub cboStandbyDtl_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then cboStandbyDtl.ListIndex = -1
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cboStatus_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
End Sub

Private Sub cmdAction_Click(Index As Integer)
Dim strMsg As String
    cboCallType.ListIndex = 1
    chkCancel.Enabled = True
    txtCancelReason.Enabled = True
    chkReopen.Enabled = False
    blnReopen = False
        
    lstCommon.ListItems.Clear
    cmdok.Enabled = True
    cmdInsert.Enabled = False
    Call doModEnable(False)
    cmdAllotedOn.Enabled = True
    cmdAttDate.Enabled = True
    cmdComDate.Enabled = True
    lblEngineer.Tag = ""
    lblResolution = ""
    lblResponse = ""
    
    SSTCall.Tab = 0
    
    msfDisplayDtl.Rows = 1
    cboCallStatus.ListIndex = -1
    Call doInitializeCntrls
    
    If optFilter(1).Value = True And Index = 1 Then
'       Call doLockFrame(False)
'       fraMain.Enabled = True
       Call DoEnableCntrl(False)
       chkReopen.Enabled = True
       blnReopen = True
    Else
       Call doLockFrame(True)
       Call DoEnableCntrl(True)
    End If
    Call doClear(Me)
    
    fraMcDtl.Visible = False
    mnvAttdate.Visible = False
    mnvCompDate.Visible = False
    mnvAllotted.Visible = False
    
    DTPStandbydt = glblServerDate
    DTPReplaceDt = glblServerDate
    mnvCompDate.MaxDate = glblServerDate
    mnvAttdate.MaxDate = glblServerDate
    DTPReplaceDt.MaxDate = glblServerDate
    mnvAllotted.MaxDate = glblServerDate
    
    Select Case Index
           
           Case 0
                strMode = "INSERT"
                chkCancel.Enabled = False
                txtCancelReason.Enabled = False
                chkReopen.Enabled = False
                
                fraCall.Visible = True
                cboPriority.ListIndex = 0
                Call doModEnable(True)
                Call doEnable(False)
                cmdInsert.Enabled = True
                txtEngArea(0) = udtsourceInfo.strSourceName
                lblEngArea(0).Tag = udtsourceInfo.strSourceID
                
           Case 1
                If lvwCallHandling.SelectedItem Is Nothing Then Exit Sub
                strMode = "MODIFY"
                Call doEnable(False)
                Call doAssign
                If msfDisplayDtl.Rows > 1 Then
                   chkCancel.Enabled = False
                Else
                   chkCancel.Enabled = True
                End If
                txtEngArea(0) = udtsourceInfo.strSourceName
                lblEngArea(0).Tag = udtsourceInfo.strSourceID
                fraCall.Visible = True
                txtSearch.Enabled = False
           
           Case 2
                strMode = "DELETE"
                If lvwCallHandling.SelectedItem Is Nothing Then Exit Sub
                strMsg = MsgBox("Registration No :- " & lvwCallHandling.SelectedItem.SubItems(3) & vbCrLf & "Do You Want To Delete The Record", vbYesNo, "CSMS")
''                strMsg = MsgBox("Do You Want To Delete The Record", vbYesNo)
                
                If strMsg = vbYes Then
                   Call doDeleterecord
                   Call doExecuteQry
                   optFilter(0).Value = True
                   Call doMsgDisplay("ASSL2026")
                End If
           Case 3
                If lvwCallHandling.SelectedItem Is Nothing Then Exit Sub
                strMode = "VIEW"
                Call doAssign
                Call doLockFrame(False)
                cmdAllotedOn.Enabled = False
                cmdAttDate.Enabled = False
                cmdComDate.Enabled = False
                fraCall.Visible = True
                
           Case 4
                strMode = "PRINT"
                
           Case 5
                Unload Me
                Exit Sub
    End Select
    lblHeading.Caption = strMode
    
End Sub

Private Function doDeleterecord()
Dim strCallId As String
Dim strsql As String
    strCallId = lvwCallHandling.SelectedItem.SubItems(3)
    strsql = "Delete from Tbl_CallHeader where T_RegNo ='" & strCallId & "'"
    Call doSqlDelete(strsql)
    
    strsql = "Delete from Tbl_CallDetails where T_RegNo ='" & strCallId & "'"
    Call doSqlDelete(strsql)

End Function

Private Function doLockFrame(blnFlag As Boolean)
    fraMain.Enabled = blnFlag
    fraAssistance.Enabled = blnFlag
End Function

Private Function doModEnable(blnFlag As Boolean)
    cboCallType.Enabled = blnFlag
    dtpCallDate.Enabled = blnFlag
    dtpCallTime.Enabled = blnFlag
End Function

Private Function doAssign()
Dim adrsHeader As New ADODB.Recordset
Dim adrsDtls As New ADODB.Recordset
Dim adrsCategory As New ADODB.Recordset
Dim strCallId As String
Dim strsql As String
Dim iLoop As Integer

strCallId = lvwCallHandling.SelectedItem.SubItems(3)

strsql = " Select a.N_RecordId, a.T_CallType,a.T_CustCode,a.T_CustName,a.T_CustArea,a.T_CustDept," & _
         " a.T_CustAddr,a.T_InstArea,a.T_InstDept,a.T_SLAType,a.T_ServiceType," & _
         " a.D_RegDate,a.DT_RegTime,a.T_RegNo,a.T_Webflag,a.T_Make,a.T_MachineType," & _
         " a.T_machineModelName,a.T_Configuration,a.T_MachineNumber,a.N_Qty,a.T_city," & _
         " a.T_MachineStatus,a.T_Priority,a.B_EngAlloted,a.T_EngineerCode,a.N_Problem_Code," & _
         " a.T_ProblemReported,a.T_Remarks,a.B_HWReplace,a.T_RepMake,a.T_RepMachineType," & _
         " a.T_RepmachineModelName,a.T_SpareConfig,a.T_CallStatus,a.D_AllotedDate," & _
         " a.T_Response,a.T_Resolution,T_OENo,T_ICNO," & _
         " a.DT_AllotedTime,a.D_CompletedDate,a.DT_CompletedTime,b.T_Problem_Desc FROM  " & _
         " Tbl_CallHeader as a, Tbl_Prob_Desc_Master as b  Where  a.T_RegNo ='" & strCallId & "' " & _
         " AND  a.N_Problem_Code =b.N_Problem_Code"
   
Call doSqlSelect(strsql, adrsHeader)

If adrsHeader.RecordCount > 0 Then
   If adrsHeader("T_CallType") <> "" Then
      If adrsHeader("T_CallType") = "PC" Then cboCallType.ListIndex = 0
      If adrsHeader("T_CallType") = "BD" Then cboCallType.ListIndex = 1
      If adrsHeader("T_CallType") = "IC" Then cboCallType.ListIndex = 2
      If adrsHeader("T_CallType") = "PM" Then cboCallType.ListIndex = 3
      If adrsHeader("T_CallType") = "OT" Then cboCallType.ListIndex = 4
   End If
   
   If adrsHeader("T_CustCode") <> "" Then lblCustName.Tag = adrsHeader("T_CustCode")
   If adrsHeader("T_CustName") <> "" Then txtCustomerName = adrsHeader("T_CustName")
   If adrsHeader("T_CustArea") <> "" Then txtAreaName = adrsHeader("T_CustArea")
   If adrsHeader("T_CustDept") <> "" Then txtDept = adrsHeader("T_CustDept")
   If adrsHeader("T_CustAddr") <> "" Then txtAddress = adrsHeader("T_CustAddr")
   If adrsHeader("T_InstArea") <> "" Then txtInstArea = adrsHeader("T_InstArea")
   If adrsHeader("T_InstDept") <> "" Then txtInstDept = adrsHeader("T_InstDept")
   
   If adrsHeader("T_SLAType") <> "" Then
      If adrsHeader("T_SLAType") = "N" Then cboSlaType.ListIndex = 0
      If adrsHeader("T_SLAType") = "S" Then cboSlaType.ListIndex = 1
   End If
   
   If adrsHeader("T_ServiceType") <> "" Then txtSerType = adrsHeader("T_ServiceType")
   If adrsHeader("D_RegDate") <> "" Then dtpCallDate = Format(adrsHeader("D_RegDate"), glblDateFormat)
   If adrsHeader("DT_RegTime") <> "" Then dtpCallTime = adrsHeader("DT_RegTime")
   If adrsHeader("T_RegNo") <> "" Then txtCallNo = adrsHeader("T_RegNo")
   If adrsHeader("N_RecordId") <> "" Then txtCallNo.Tag = adrsHeader("N_RecordId")
   If adrsHeader("T_Make") <> "" Then txtMake(0) = adrsHeader("T_Make")
   If adrsHeader("T_machineModelName") <> "" Then
      strsql = "Select t_flag  From Tbl_machine_model  Where t_machinemodelname ='" & adrsHeader("T_machineModelName") & "' "
      Call doSqlSelect(strsql, adrsCategory)
      If adrsCategory.RecordCount > 0 Then
         If adrsCategory("t_flag") <> "" Then
            If adrsCategory("t_flag") = "M" Then cboProdCat(0).ListIndex = 0
            If adrsCategory("t_flag") = "P" Then cboProdCat(0).ListIndex = 1
            If adrsCategory("t_flag") = "S" Then cboProdCat(0).ListIndex = 2
            If adrsCategory("t_flag") = "N" Then cboProdCat(0).ListIndex = 3
         End If
      End If
   End If
   
   If adrsHeader("T_MachineType") <> "" Then txtProdType(0) = adrsHeader("T_MachineType")
   If adrsHeader("T_machineModelName") <> "" Then txtModel(0) = adrsHeader("T_machineModelName")
   If adrsHeader("T_Configuration") <> "" Then txtConfig = adrsHeader("T_Configuration")
   If adrsHeader("T_MachineNumber") <> "" Then txtMacNo = adrsHeader("T_MachineNumber")
   If adrsHeader("N_Qty") <> "" Then
      If adrsHeader("N_Qty") > 0 Then txtQty = adrsHeader("N_Qty")
   End If
   If adrsHeader("T_city") <> "" Then
      If adrsHeader("T_city") = "I" Then cboCity.ListIndex = 0
      If adrsHeader("T_city") = "O" Then cboCity.ListIndex = 1
   End If
   
   If adrsHeader("T_MachineStatus") <> "" Then
      If adrsHeader("T_MachineStatus") = "W" Then cboStatus.ListIndex = 0
      If adrsHeader("T_MachineStatus") = "A" Then cboStatus.ListIndex = 1
      If adrsHeader("T_MachineStatus") = "OW" Then cboStatus.ListIndex = 2
      If adrsHeader("T_MachineStatus") = "OA" Then cboStatus.ListIndex = 3
      If adrsHeader("T_MachineStatus") = "OTHERS" Then cboStatus.ListIndex = 4
   End If
   
   If adrsHeader("T_Priority") <> "" Then cboPriority = adrsHeader("T_Priority")
   If adrsHeader("T_EngineerCode") <> "" Then
      strsql = "Select T_EngineerName from tbl_Engineer Where  T_EngineerCode ='" & adrsHeader("T_EngineerCode") & "' "
      Call doSqlSelect(strsql, adrsDtls)
      If adrsDtls.RecordCount > 0 Then txtEngineer = adrsDtls("T_EngineerName")
      lblEngineer.Tag = adrsHeader("T_EngineerCode")
   End If
   If adrsHeader("N_Problem_Code") <> "" Then lblProblem.Tag = adrsHeader("N_Problem_Code")
   If adrsHeader("T_Problem_Desc") <> "" Then txtProblem = adrsHeader("T_Problem_Desc")
   
   If adrsHeader("T_ProblemReported") <> "" Then txtDesc = adrsHeader("T_ProblemReported")
   If adrsHeader("T_Remarks") <> "" Then txtRemarks = adrsHeader("T_Remarks")
   If adrsHeader("T_RepMake") <> "" Then txtMake(2) = adrsHeader("T_RepMake")
   If adrsHeader("T_RepMachineType") <> "" Then txtProdType(2) = adrsHeader("T_RepMachineType")
   If adrsHeader("T_RepmachineModelName") <> "" Then txtModel(2) = adrsHeader("T_RepmachineModelName")
'   If adrsHeader("T_SpareConfig") <> "" Then txtReplaceConfig = adrsHeader("T_SpareConfig")

   If adrsHeader("D_AllotedDate") <> "" Then txtAllottedOn = Format(adrsHeader("D_AllotedDate"), glblDateFormat)
   If adrsHeader("DT_AllotedTime") <> "" Then dtpAllotedTime = Format(adrsHeader("DT_AllotedTime"), glblTimeFormat)

'   If adrsHeader("D_CompletedDate") <> "" Then txtCompleted = Format(adrsHeader("D_CompletedDate"), glblDateFormat)
'   If adrsHeader("DT_CompletedTime") <> "" Then dtpCallCompletedTime = adrsHeader("DT_CompletedTime")
    
   If adrsHeader("T_Response") <> "" Then lblResponse = adrsHeader("T_Response") Else lblResponse = ""
   If adrsHeader("T_Resolution") <> "" Then lblResolution = adrsHeader("T_Resolution") Else lblResolution = ""
   If adrsHeader("T_OENo") <> "" Then txtContactPerson = adrsHeader("T_OENo")
   If adrsHeader("T_ICNO") <> "" Then txtphone = adrsHeader("T_ICNO")
    
End If

strsql = " Select a.T_CallSlipNumber,a.D_AttendedDate,a.DT_AttendedTime,a.T_PendingReason, " & _
         " a.T_AttdEngCode,b.T_EngineerName,a.T_SpareConfig  From Tbl_CallDetails as a,Tbl_Engineer as b " & _
         " Where  a.T_Regno ='" & strCallId & "' AND  a.T_AttdEngCode=b.T_EngineerCode "

Call doSqlSelect(strsql, adrsDtls)
msfDisplayDtl.Rows = 1
If adrsDtls.RecordCount > 0 Then
   adrsDtls.MoveFirst
   For iLoop = 1 To adrsDtls.RecordCount
       msfDisplayDtl.Rows = msfDisplayDtl.Rows + 1
       msfDisplayDtl.ColAlignment(0) = flexAlignLeftCenter
       msfDisplayDtl.ColAlignment(1) = flexAlignLeftCenter
       msfDisplayDtl.ColAlignment(2) = flexAlignLeftCenter
       msfDisplayDtl.ColAlignment(3) = flexAlignLeftCenter
       msfDisplayDtl.ColAlignment(4) = flexAlignLeftCenter
       
       If adrsDtls("T_CallSlipNumber") <> "" Then msfDisplayDtl.TextMatrix(iLoop, 0) = adrsDtls("T_CallSlipNumber")
       If adrsDtls("D_AttendedDate") <> "" Then msfDisplayDtl.TextMatrix(iLoop, 1) = Format(adrsDtls("D_AttendedDate"), glblDateFormat)
       If adrsDtls("DT_AttendedTime") <> "" Then msfDisplayDtl.TextMatrix(iLoop, 2) = adrsDtls("DT_AttendedTime")
       If adrsDtls("T_PendingReason") <> "" Then msfDisplayDtl.TextMatrix(iLoop, 3) = adrsDtls("T_PendingReason")
       If adrsDtls("T_EngineerName") <> "" Then msfDisplayDtl.TextMatrix(iLoop, 4) = adrsDtls("T_EngineerName")
       If adrsDtls("T_SpareConfig") <> "" Then msfDisplayDtl.TextMatrix(iLoop, 5) = adrsDtls("T_SpareConfig")
                     
       adrsDtls.MoveNext
   Next iLoop
End If
End Function

Private Sub cmdAllotedOn_Click()
    mnvAllotted.Visible = True
End Sub

Private Sub cmdAttDate_Click()
    mnvAttdate.Visible = True
End Sub

'Private Function doEnableCancel(blnFlag As Boolean)
'    chkCancel.Enabled = blnFlag
'    txtCancelReason.Enabled = blnFlag
'    chkReopen.Enabled = blnFlag
'End Function

Private Sub cmdCancel_Click()
    optFilter(0).Value = True
'    If strMode = "VIEW" Or blnReopen = True Then Call doUnlockme
    blnReopen = False
    fraCall.Visible = False
End Sub

Private Sub cmdComDate_Click()
    mnvCompDate.Visible = True
End Sub

Private Sub cmdFlexCancel_Click()
    txtCustomerName = ""
    txtDept = ""
    txtAreaName = ""
    
    lblCustName.Tag = ""
    lblDept.Tag = ""
    lblArea.Tag = ""
    fraMcDtl.Visible = False
    
End Sub

Private Sub cmdGo_Click(Index As Integer)
Select Case Index
    Case 0
         If Trim(txtCustomer(2)) <> "" And IsDate(txtCustomer(2)) = False Then
            Call doMsgDisplay("ASSL4004")
            Exit Sub
        End If
        Call doSearchRecord
        Call doLoadListview(0)
    Case 1
        txtCustomer(0) = ""
        txtCustomer(1) = ""
        txtCustomer(2) = ""
        txtCustomer(3) = ""
End Select
End Sub

Private Sub cmdInsert_Click()
    Call dofrmPosition(frmNewCustomer, "MN103")
End Sub

Private Sub cmdok_Click()
Dim dtAllotted As Date
Dim dtAttended As Date
Dim dtCompleted As Date

    If Trim(txtCustomerName) = "" Then
       Call doMsgDisplay("ASSL2009", "Customer Name", " Empty")
       Exit Sub
    End If
    If getformValidate(Me, txtAddress, cboProdCat(0), txtMake(0), txtProdType(0), txtModel(0), txtProblem, cboCity, cboPriority, cboStatus) = False Then
       SSTCall.Tab = 0
       Exit Sub
    End If
    
    If Trim(txtAllottedOn) <> "" Then
       If getformValidate(Me, txtEngineer) = False Then
          SSTCall.Tab = 0
          Exit Sub
       End If
    ElseIf Trim(txtEngineer) <> "" Then
       If getformValidate(Me, txtAllottedOn) = False Then
          SSTCall.Tab = 0
          Exit Sub
       End If
    End If
    
    If Trim(txtAttDate) <> "" Then
       If getformValidate(Me, txtAllottedOn, txtEngArea(0), txtEngName(0), txtActionTaken, cboCallStatus, cboStandbyDtl) = False Then
          SSTCall.Tab = 1
          Exit Sub
       End If
'    ElseIf Trim(txtEngArea(0)) <> "" Then
'       If getformValidate(Me, txtAllottedOn, txtAttDate, txtEngName(0), txtActionTaken, cboCallStatus, cboStandbyDtl) = False Then Exit Sub
    ElseIf Trim(txtEngName(0)) <> "" Then
       If getformValidate(Me, txtAllottedOn, txtAttDate, txtEngArea(0), txtActionTaken, cboCallStatus, cboStandbyDtl) = False Then Exit Sub
    ElseIf cboCallStatus <> "" Then
       If getformValidate(Me, txtAllottedOn, txtAttDate, txtEngArea(0), txtEngName(0), txtActionTaken, cboStandbyDtl) = False Then Exit Sub
    ElseIf Trim(cboPendingReason) <> "" Then
       If getformValidate(Me, txtAllottedOn, txtAttDate, txtEngArea(0), txtEngName(0), txtActionTaken, cboCallStatus, cboStandbyDtl) = False Then Exit Sub
    End If
    
    If cboCallStatus.ListIndex = 0 Then
       If getformValidate(Me, cboRepair, cboReplacegiven, txtCompleted) = False Then Exit Sub
    ElseIf cboCallStatus.ListIndex = 2 Then
       If getformValidate(Me, cboPendingReason) = False Then Exit Sub
    End If
    
    If cboPendingReason.ListIndex = 0 Then
       If getformValidate(Me, txtPendingConfig) = False Then Exit Sub
    End If
    
    If cboStandbyDtl.ListIndex = 0 Then
       If getformValidate(Me, txtAttDate, txtStandByConfig) = False Then Exit Sub
    End If
    
    If cboReplacegiven.ListIndex = 0 Then
       If getformValidate(Me, txtAttDate, txtReplaceConfig) = False Then Exit Sub
    End If
    
    ''''''''''''''''''
    
    If Trim(txtAllottedOn) <> "" Then
       dtAllotted = txtAllottedOn
       If doDateValidate(dtpCallDate, txtAllottedOn) Then
          Call doMsgDisplay("ASSL2014", "Allotted Date", "Registration Date")
          If txtAllottedOn.Enabled = True Then txtAllottedOn.SetFocus
          Exit Sub
       End If
       
       If dtpCallDate = dtAllotted And dtpCallTime > dtpAllotedTime Then
          Call doMsgDisplay("ASSL2014", "Allotted Time", "Registration Time")
          If dtpAllotedTime.Enabled = True Then dtpAllotedTime.SetFocus
          Exit Sub
       End If
    End If
    
    If Trim(txtAttDate) <> "" Then
       dtAllotted = txtAllottedOn
       dtAttended = txtAttDate
       
       If doDateValidate(txtAllottedOn, txtAttDate) Then
          Call doMsgDisplay("ASSL2014", "Attended Date", "Allotted Date")
          If txtAttDate.Enabled = True Then txtAttDate.SetFocus
          Exit Sub
       End If
       
       If dtAttended = dtAllotted And dtpAllotedTime > dtpAttendedTime Then
          Call doMsgDisplay("ASSL2014", "Attended Time", "Allotted Time")
          If dtpAttendedTime.Enabled = True Then dtpAttendedTime.SetFocus
          Exit Sub
       End If
       
    End If
    
    If Trim(txtCompleted) <> "" Then
       dtAllotted = txtAllottedOn
       If txtAttDate <> "" Then dtAttended = txtAttDate
       If txtCompleted <> "" Then dtCompleted = txtCompleted
       If txtAttDate <> "" Then
            If doDateValidate(txtAttDate, dtCompleted) Then
               Call doMsgDisplay("ASSL2014", "Completed Date", "Attended Date")
               If txtCompleted.Enabled = True Then txtCompleted.SetFocus
               Exit Sub
            End If
       End If
       
       If dtAttended = dtCompleted And dtpAttendedTime > dtpCallCompletedTime Then
          Call doMsgDisplay("ASSL2014", "Allotted Time", "Completed Time")
          If dtpCallCompletedTime.Enabled = True Then dtpCallCompletedTime.SetFocus
          Exit Sub
       End If
       
    End If
        
    '''''''''''''''''''''''''''
    
    If strMode = "INSERT" Then
       If doDbInsert = True Then
          cmdok.Enabled = False
          Call doMsgDisplay("ASSL9999", "Call  Registered" & vbCrLf & " Registration No - " & txtCallNo)
          Call doExecuteQry
          optFilter(0).Value = True
          blnReopen = False
          fraCall.Visible = False
       Else
          Exit Sub
       End If
    ElseIf strMode = "MODIFY" Then
       If dodbUpdate = True Then
          cmdok.Enabled = False
          Call doMsgDisplay("ASSL2015", "Updated")
          Call doExecuteQry
          optFilter(0).Value = True
          blnReopen = False
          fraCall.Visible = False
       Else
          Exit Sub
       End If
    ElseIf strMode = "VIEW" Then
       optFilter(0).Value = True
       blnReopen = False
       fraCall.Visible = False
'      Call doUnlockme
    End If
End Sub

Private Function doDbInsert() As Boolean
Dim strCallStatus As String
Dim strCallType As String
Dim strStatus As String
Dim strsql As String
Dim blnEngineer As Boolean
Dim blnRepair As Boolean
Dim blnReplace As Boolean
Dim dblRegAllot As Double
Dim dblRegComp As Double
Dim dblRegAtten As Double
Dim dblAllotAtten As Double
Dim dblAllotComp As Double
Dim intVisit As Integer

Dim strSlaType As String

If cboCallType.ListIndex = 0 Then strCallType = "PC"
If cboCallType.ListIndex = 1 Then strCallType = "BD"
If cboCallType.ListIndex = 2 Then strCallType = "IC"
If cboCallType.ListIndex = 3 Then strCallType = "PM"
If cboCallType.ListIndex = 4 Then strCallType = "OT"

If cboStatus.ListIndex = 0 Then strStatus = "W"
If cboStatus.ListIndex = 1 Then strStatus = "A"
If cboStatus.ListIndex = 2 Then strStatus = "OW"
If cboStatus.ListIndex = 3 Then strStatus = "OA"
If cboStatus.ListIndex = 4 Then strStatus = "OTHERS"


If cboSlaType.ListIndex = 0 Then strSlaType = "N"
If cboSlaType.ListIndex = 1 Then strSlaType = "S"

If cboCallStatus <> "" Then strCallStatus = cboCallStatus Else strCallStatus = "Pending"

If cboRepair.ListIndex = 0 Then blnRepair = True Else blnRepair = False

If cboReplacegiven.ListIndex = 0 Then blnReplace = True Else blnReplace = False

If Trim(txtEngineer) <> "" Then blnEngineer = True Else blnEngineer = False

If Trim(txtAttDate) <> "" Then intVisit = 1 Else intVisit = 0

    If cboSlaType.ListIndex = 0 Then
        If Trim(txtAllottedOn) <> "" Then
           dblRegAllot = gatElapsedTime(dtpCallDate, dtpCallTime, txtAllottedOn, dtpAllotedTime)
        End If
        
        If Trim(txtCompleted) <> "" Then
           dblRegComp = gatElapsedTime(dtpCallDate, dtpCallTime, txtCompleted, dtpCallCompletedTime)
        End If
        
        If Trim(txtAttDate) <> "" Then
           dblRegAtten = gatElapsedTime(dtpCallDate, dtpCallTime, txtAttDate, dtpAttendedTime)
        End If
        
        If Trim(txtAllottedOn) <> "" And Trim(txtAttDate) <> "" Then
           dblAllotAtten = gatElapsedTime(txtAllottedOn, dtpAllotedTime, txtAttDate, dtpAttendedTime)
        End If
        
        If Trim(txtAllottedOn) <> "" And Trim(txtCompleted) <> "" Then
           dblAllotComp = gatElapsedTime(txtAllottedOn, dtpAllotedTime, txtCompleted, dtpCallCompletedTime)
        End If
    ElseIf cboSlaType.ListIndex = 1 Then
        If Trim(txtAllottedOn) <> "" Then
           dblRegAllot = getTimeDiff(dtpCallDate, dtpCallTime, txtAllottedOn, dtpAllotedTime)
        End If
        
        If Trim(txtCompleted) <> "" Then
           dblRegComp = getTimeDiff(dtpCallDate, dtpCallTime, txtCompleted, dtpCallCompletedTime)
        End If
        
        If Trim(txtAttDate) <> "" Then
           dblRegAtten = getTimeDiff(dtpCallDate, dtpCallTime, txtAttDate, dtpAttendedTime)
        End If
        
        If Trim(txtAllottedOn) <> "" And Trim(txtAttDate) <> "" Then
           dblAllotAtten = getTimeDiff(txtAllottedOn, dtpAllotedTime, txtAttDate, dtpAttendedTime)
        End If
        
        If Trim(txtAllottedOn) <> "" And Trim(txtCompleted) <> "" Then
           dblAllotComp = getTimeDiff(txtAllottedOn, dtpAllotedTime, txtCompleted, dtpCallCompletedTime)
        End If
        
    End If
    
    On Error GoTo ERR_HANDLER
    adcnDb.BeginTrans
        
    Call doReplaceQuotes(Me)
        
    If strCallType = "PC" Then
       Call doDocgen("PCUST", True)
       lblCustName.Tag = udtdocInfo.docNo
       strsql = " Insert InTo tbl_PerCallCust(n_recordid,T_CustCode,T_CustName,T_CallStatus," & _
                " T_sourceid,T_usercontrolid,D_updateddate)   VALUES  (" & udtdocInfo.docRecordNo & "," & _
                " '" & lblCustName.Tag & "','" & txtCustomerName & "','" & Mid(strCallStatus, 1, 1) & "'," & _
                " '" & udtsourceInfo.strSourceID & "','" & udtUserInfo.userId & "'," & _
                " " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & ")"
                
       If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER
    End If
    
    Call doDocgen("CALL", True)
    txtCallNo = Mid(Year(dtpCallDate), 3, 2) & Format(Month(dtpCallDate), "00") & Format(Day(dtpCallDate), "00") & udtdocInfo.docNo
'    txtCallNo = udtdocInfo.docPrefixNo
    
    strsql = " Insert InTo Tbl_CallHeader (N_RecordId,T_CallType,T_CustCode,T_CustName," & _
             " T_CustArea,T_CustDept,T_CustAddr,T_InstArea,T_InstDept,T_SLAType," & _
             " T_ServiceType,D_RegDate,DT_RegTime,T_RegNo,T_Webflag,T_Make," & _
             " T_MachineType,T_machineModelName,T_Configuration,T_MachineNumber," & _
             " N_Qty,T_city,T_MachineStatus,T_Priority,B_EngAlloted,T_EngineerCode," & _
             " N_Problem_Code,T_ProblemReported,T_Remarks,b_HwRepair,B_HWReplace," & _
             " T_SpareConfig,T_CallStatus,T_cancelflag,N_Visits,d_updateddate," & _
             " T_year,T_Sourceid,T_Response,T_Resolution,T_OENo,T_ICNO"
             
             
    If Trim(txtAllottedOn) <> "" Then strsql = strsql & ", N_reg_vs_alo"
          
    If Trim(txtCompleted) <> "" Then strsql = strsql & " ,N_reg_vs_comp"
           
    If Trim(txtAttDate) <> "" Then strsql = strsql & " ,n_reg_vs_first_atnd"
                   
    If Trim(txtAllottedOn) <> "" And Trim(txtAttDate) <> "" Then strsql = strsql & " ,n_alo_vs_first_atnd"
           
    If Trim(txtAllottedOn) <> "" And Trim(txtCompleted) <> "" Then strsql = strsql & " ,N_alo_vs_comp"
             
    If Trim(txtAllottedOn) <> "" Then strsql = strsql & " ,D_AllotedDate,DT_AllotedTime"
    
    If Trim(txtCompleted) <> "" Then strsql = strsql & " ,D_CompletedDate,DT_CompletedTime"
    
    If cboReplacegiven.ListIndex = 0 Then strsql = strsql & " , D_ReplaceGiven"
    
    If cboRepair.ListIndex = 0 Then strsql = strsql & " , D_Repairgiven"
    
    strsql = strsql & " ) VALUES ( "
    strsql = strsql & " " & udtdocInfo.docRecordNo & ",'" & strCallType & "','" & lblCustName.Tag & "'," & _
             " '" & txtCustomerName & "','" & txtAreaName & "','" & txtDept & "', " & _
             " '" & Trim(txtAddress) & "','" & Trim(txtInstArea) & "', '" & Trim(txtInstDept) & "'," & _
             " '" & strSlaType & "','" & txtSerType & "'," & _
             " " & glblDateConnect & Format(dtpCallDate, glblDateFormat) & glblDateConnect & " ," & _
             " " & glblDateConnect & Format(dtpCallTime, glblTimeFormat) & glblDateConnect & " ," & _
             " '" & txtCallNo & "','L','" & txtMake(0) & "','" & txtProdType(0) & "', " & _
             " '" & txtModel(0) & "','" & txtConfig & "','" & txtMacNo & "'," & Val(txtQty) & "," & _
             " '" & UCase(Mid(cboCity, 1, 1)) & "','" & strStatus & "','" & cboPriority & "'," & _
             " " & blnEngineer & ",'" & lblEngineer.Tag & "','" & lblProblem.Tag & "'," & _
             " '" & txtDesc & "','" & txtRemarks & "'," & blnRepair & "," & blnReplace & "," & _
             " '" & txtReplaceConfig & "','" & strCallStatus & "','A'," & intVisit & "," & _
             " " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " ," & _
             " '" & Year(glblServerDate) & "','" & udtsourceInfo.strSourceID & "'," & _
             " '" & lblResponse & "','" & lblResolution & "','" & Trim(txtContactPerson) & "'," & _
             " '" & Trim(txtphone) & "' "

    If Trim(txtAllottedOn) <> "" Then strsql = strsql & ", " & dblRegAllot & " "
          
    If Trim(txtCompleted) <> "" Then strsql = strsql & " ," & dblRegComp & " "
           
    If Trim(txtAttDate) <> "" Then strsql = strsql & " ," & dblRegAtten & ""
                   
    If Trim(txtAllottedOn) <> "" And Trim(txtAttDate) <> "" Then strsql = strsql & " ," & dblAllotAtten & " "
           
    If Trim(txtAllottedOn) <> "" And Trim(txtCompleted) <> "" Then strsql = strsql & " ," & dblAllotComp & " "

    If Trim(txtAllottedOn) <> "" Then strsql = strsql & "," & glblDateConnect & Format(txtAllottedOn, glblDateFormat) & glblDateConnect & " ," & _
             " " & glblDateConnect & Format(dtpAllotedTime, glblTimeFormat) & glblDateConnect & ""

    If Trim(txtCompleted) <> "" Then strsql = strsql & "," & glblDateConnect & Format(txtCompleted, glblDateFormat) & glblDateConnect & " ," & _
             " " & glblDateConnect & Format(dtpCallCompletedTime, glblTimeFormat) & glblDateConnect & ""
    
    If cboReplacegiven.ListIndex = 0 Then strsql = strsql & " , " & glblDateConnect & Format(DTPReplaceDt, glblDateFormat) & glblDateConnect & ""
    
    If cboRepair.ListIndex = 0 Then strsql = strsql & " , " & glblDateConnect & Format(dtpRepair, glblDateFormat) & glblDateConnect & ""
    
    strsql = strsql & " )"
    
    If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER
    
    If Trim(txtAttDate) <> "" Then
    
       strsql = " Insert InTo Tbl_CallDetails (HeaderRec_Id, " & _
                " T_Regno,T_WebFlag,T_AttdEngCode," & _
                " T_ActionTaken,T_PendingReason," & _
                " T_SpareConfig,T_SpareDocNo,T_CallSlipNumber," & _
                " T_StandByFlag," & _
                " T_StdByConfig,T_sourceid,T_Year "
       If cboStandbyDtl.ListIndex = 0 Then strsql = strsql & ",D_StandbyGiven "
       If Trim(txtAttDate) <> "" Then strsql = strsql & " ,N_AttendedSno,D_AttendedDate,DT_AttendedTime "
        
       strsql = strsql & " ) VALUES ( "
       strsql = strsql & " " & udtdocInfo.docRecordNo & ",'" & txtCallNo & "','L'," & _
                "'" & lblAllotEng(0).Tag & "','" & Trim(txtActionTaken) & "'," & _
                "'" & cboPendingReason & "'," & _
                "'" & Trim(txtPendingConfig) & "','" & txtOrder & "','" & txtCallSlipNo & "'," & _
                "'" & UCase(Mid(cboStandbyDtl, 1, 1)) & "'," & _
                "'" & txtStandByConfig & "','" & udtsourceInfo.strSourceID & "'," & _
                "'" & Year(glblServerDate) & "'"
                 
       If cboStandbyDtl.ListIndex = 0 Then strsql = strsql & "," & glblDateConnect & Format(DTPStandbydt, glblDateFormat) & glblDateConnect & " "

       If Trim(txtAttDate) <> "" Then strsql = strsql & ",'1'," & glblDateConnect & Format(txtAttDate, glblDateFormat) & glblDateConnect & " ," & _
                " " & glblDateConnect & Format(dtpAttendedTime, glblTimeFormat) & glblDateConnect & ""
       strsql = strsql & " )"
        
       If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER
    End If
   
    adcnDb.CommitTrans
    doDbInsert = True
    Exit Function
    
ERR_HANDLER:
    adcnDb.RollbackTrans
    Call doMsgDisplay("ASSL2016")
    doDbInsert = False



End Function

Private Function dodbUpdate() As Boolean
Dim strCallStatus As String
Dim strCancelFlag As String
Dim strsql As String
Dim blnEngineer As Boolean
Dim blnReplace As Boolean
Dim dblRegAllot As Double
Dim dblRegComp As Double
Dim dblRegAtten As Double
Dim dblAllotAtten As Double
Dim dblAllotComp As Double
Dim intVisit As Integer


If cboCallStatus <> "" Then strCallStatus = cboCallStatus Else strCallStatus = "Pending"

If cboReplacegiven.ListIndex = 0 Then blnReplace = True Else blnReplace = False

If Trim(txtEngineer) <> "" Then blnEngineer = True Else blnEngineer = False

If Trim(txtAttDate) <> "" Then intVisit = msfDisplayDtl.Rows Else intVisit = msfDisplayDtl.Rows - 1

If chkCancel.Value = 1 Then strCancelFlag = "C" Else strCancelFlag = "A"

'Check for the SLA type
    If cboSlaType.ListIndex = 0 Then
        If Trim(txtAllottedOn) <> "" Then
           dblRegAllot = gatElapsedTime(dtpCallDate, dtpCallTime, txtAllottedOn, dtpAllotedTime)
        End If
        
        If Trim(txtCompleted) <> "" Then
           dblRegComp = gatElapsedTime(dtpCallDate, dtpCallTime, txtCompleted, dtpCallCompletedTime)
        End If
        
        If Trim(txtAttDate) <> "" Then
           dblRegAtten = gatElapsedTime(dtpCallDate, dtpCallTime, txtAttDate, dtpAttendedTime)
        End If
        
        If Trim(txtAllottedOn) <> "" And Trim(txtAttDate) <> "" Then
           dblAllotAtten = gatElapsedTime(txtAllottedOn, dtpAllotedTime, txtAttDate, dtpAttendedTime)
        End If
        
        If Trim(txtAllottedOn) <> "" And Trim(txtCompleted) <> "" Then
           dblAllotComp = gatElapsedTime(txtAllottedOn, dtpAllotedTime, txtCompleted, dtpCallCompletedTime)
        End If
    ElseIf cboSlaType.ListIndex = 1 Then
        If Trim(txtAllottedOn) <> "" Then
           dblRegAllot = getTimeDiff(dtpCallDate, dtpCallTime, txtAllottedOn, dtpAllotedTime)
        End If
        
        If Trim(txtCompleted) <> "" Then
           dblRegComp = getTimeDiff(dtpCallDate, dtpCallTime, txtCompleted, dtpCallCompletedTime)
        End If
        
        If Trim(txtAttDate) <> "" Then
           dblRegAtten = getTimeDiff(dtpCallDate, dtpCallTime, txtAttDate, dtpAttendedTime)
        End If
        
        If Trim(txtAllottedOn) <> "" And Trim(txtAttDate) <> "" Then
           dblAllotAtten = getTimeDiff(txtAllottedOn, dtpAllotedTime, txtAttDate, dtpAttendedTime)
        End If
        
        If Trim(txtAllottedOn) <> "" And Trim(txtCompleted) <> "" Then
           dblAllotComp = getTimeDiff(txtAllottedOn, dtpAllotedTime, txtCompleted, dtpCallCompletedTime)
        End If
        
    End If
    
    On Error GoTo ERR_HANDLER
    adcnDb.BeginTrans
        
    strsql = " Update Tbl_CallHeader Set T_MachineNumber='" & txtMacNo & "'," & _
             " T_city='" & UCase(Mid(cboCity, 1, 1)) & "',T_Priority='" & cboPriority & "', " & _
             " B_EngAlloted=" & blnEngineer & ",T_EngineerCode='" & lblEngineer.Tag & "'," & _
             " N_Problem_Code='" & lblProblem.Tag & "',T_ProblemReported='" & txtDesc & "'," & _
             " T_Remarks='" & txtRemarks & "',B_HWReplace=" & blnReplace & "," & _
             " T_SpareConfig='" & txtReplaceConfig & "',T_OENo ='" & Trim(txtContactPerson) & "'," & _
             " T_CallStatus='" & strCallStatus & "',T_ICNO ='" & Trim(txtphone) & "', " & _
             " N_Visits=" & intVisit & ",T_year='" & Year(glblServerDate) & "'," & _
             " d_updateddate=" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " "
             
    If msfDisplayDtl.Rows = 1 Then
             
        If Trim(txtAllottedOn) <> "" Then strsql = strsql & ", N_reg_vs_alo=" & dblRegAllot & ""
                       
        If Trim(txtAttDate) <> "" Then strsql = strsql & " ,n_reg_vs_first_atnd =" & dblRegAtten & ""
                       
        If Trim(txtAllottedOn) <> "" And Trim(txtAttDate) <> "" Then strsql = strsql & " ,n_alo_vs_first_atnd=" & dblAllotAtten & ""
           
    End If
           
    If Trim(txtCompleted) <> "" Then strsql = strsql & " ,N_reg_vs_comp=" & dblRegComp & ""
    If Trim(txtAllottedOn) <> "" And Trim(txtCompleted) <> "" Then strsql = strsql & " ,N_alo_vs_comp = " & dblAllotComp & " "
           
             
    If Trim(txtAllottedOn) <> "" Then strsql = strsql & " , " & _
            " D_AllotedDate=" & glblDateConnect & Format(txtAllottedOn, glblDateFormat) & glblDateConnect & " ," & _
            " DT_AllotedTime = " & glblDateConnect & Format(dtpAllotedTime, glblTimeFormat) & glblDateConnect & ""
    If Trim(txtCompleted) <> "" Then strsql = strsql & " , " & _
            " D_CompletedDate=" & glblDateConnect & Format(txtCompleted, glblDateFormat) & glblDateConnect & " ," & _
            " DT_CompletedTime=" & glblDateConnect & Format(dtpCallCompletedTime, glblTimeFormat) & glblDateConnect & ""
        
    If chkCancel.Value = 1 Then strsql = strsql & " ,T_cancelflag='C', " & _
            " T_CancelledBy = '" & txtCancelReason & "', " & _
            " D_canceldate=" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " ," & _
            " DT_canceltime = " & glblDateConnect & Format(glblServerTime, glblTimeFormat) & glblDateConnect & ""
    
    If chkReopen.Value = 1 Then strsql = strsql & " ,B_Reopened = True, " & _
            " N_ReopenCount = N_ReopenCount + 1 , " & _
            " D_ReopenDate=" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " ," & _
            " DT_ReopenTime = " & glblDateConnect & Format(glblServerTime, glblTimeFormat) & glblDateConnect & ""
    
    If cboReplacegiven.ListIndex = 0 Then strsql = strsql & " , D_ReplaceGiven =" & glblDateConnect & Format(DTPReplaceDt, glblDateFormat) & glblDateConnect & " "
    
    strsql = strsql & " Where T_RegNo ='" & txtCallNo & "' "
    
    If doSqlUpdate(strsql) = False Then GoTo ERR_HANDLER
    
    If Trim(txtAttDate) <> "" Then
    
'       strsql = " Insert InTo Tbl_CallDetails (HeaderRec_Id, " & _
'                " T_Regno,T_WebFlag,T_AttdEngCode," & _
'                " T_ActionTaken,T_PendingReason,T_SpareConfig,T_SpareDocNo,T_CallSlipNumber," & _
'                " T_StandByFlag," & _
'                " T_StdByConfig,T_sourceid,T_Year "
'       If Trim(txtAttDate) <> "" Then strsql = strsql & " ,N_AttendedSno,D_AttendedDate,DT_AttendedTime "
'
'       strsql = strsql & " ) VALUES ( "
'       strsql = strsql & " " & txtCallNo.Tag & ",'" & txtCallNo & "','L','" & lblAllotEng(0).Tag & "'," & _
'                "'" & Trim(txtActionTaken) & "','" & cboPendingReason & "'," & _
'                "'" & Trim(txtPendingConfig) & "','" & txtOrderNo & "','" & txtCallSlipNo & "'," & _
'                "'" & UCase(Mid(cboStandbyDtl, 1, 1)) & "','" & txtStandByConfig & "'," & _
'                "'" & udtsourceInfo.strSourceID & "','" & Year(glblServerDate) & "'"
'
'       If Trim(txtAttDate) <> "" Then strsql = strsql & "," & intVisit & "," & glblDateConnect & Format(txtAttDate, glblDateFormat) & glblDateConnect & " ," & _
'                " " & glblDateConnect & Format(dtpAttendedTime, glblTimeFormat) & glblDateConnect & ""
'       strsql = strsql & " )"
    
        strsql = " Insert InTo Tbl_CallDetails (HeaderRec_Id, " & _
                " T_Regno,T_WebFlag,T_AttdEngCode," & _
                " T_ActionTaken,T_PendingReason," & _
                " T_SpareConfig,T_SpareDocNo,T_CallSlipNumber," & _
                " T_StandByFlag," & _
                " T_StdByConfig,T_sourceid,T_Year "
       If cboStandbyDtl.ListIndex = 0 Then strsql = strsql & ",D_StandbyGiven "
       If Trim(txtAttDate) <> "" Then strsql = strsql & " ,N_AttendedSno,D_AttendedDate,DT_AttendedTime "
        
       strsql = strsql & " ) VALUES ( "
       strsql = strsql & " " & txtCallNo.Tag & ",'" & txtCallNo & "','L'," & _
                "'" & lblAllotEng(0).Tag & "','" & Trim(txtActionTaken) & "'," & _
                "'" & cboPendingReason & "'," & _
                "'" & Trim(txtPendingConfig) & "','" & txtOrder & "','" & txtCallSlipNo & "'," & _
                "'" & UCase(Mid(cboStandbyDtl, 1, 1)) & "'," & _
                "'" & txtStandByConfig & "','" & udtsourceInfo.strSourceID & "'," & _
                "'" & Year(glblServerDate) & "'"
                 
       If cboStandbyDtl.ListIndex = 0 Then strsql = strsql & "," & glblDateConnect & Format(DTPStandbydt, glblDateFormat) & glblDateConnect & " "

       If Trim(txtAttDate) <> "" Then strsql = strsql & "," & intVisit & "," & glblDateConnect & Format(txtAttDate, glblDateFormat) & glblDateConnect & " ," & _
                " " & glblDateConnect & Format(dtpAttendedTime, glblTimeFormat) & glblDateConnect & ""
       strsql = strsql & " )"
        
       If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER
    End If
    
    adcnDb.CommitTrans
    dodbUpdate = True
    Exit Function
    
ERR_HANDLER:
    adcnDb.RollbackTrans
    Call doMsgDisplay("ASSL2016")
    dodbUpdate = False
    
End Function

Private Sub dtpAllotedTime_KeyDown(KeyCode As Integer, Shift As Integer)
     Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub dtpAllotedTime_LostFocus()
'Dim dtAllotted As Date
'If Trim(txtAllottedOn) <> "" Then dtAllotted = txtAllottedOn
'
'    If dtpCallDate = dtAllotted And Format(dtpCallTime, "hh:mm AMPM") > Format(dtpAllotedTime, "hh:mm AMPM") Then
'       Call doMsgDisplay("ASSL2014", "Allotted Time", "Registration Time")
'       Exit Sub
'    End If
End Sub

Private Sub dtpAllotedTime_Validate(Cancel As Boolean)
'Dim dtAllotted As Date
'If fraCall.Visible = False Then Exit Sub
'If Trim(txtAllottedOn) <> "" Then
'   dtAllotted = txtAllottedOn
'    If dtpCallDate = dtAllotted And dtpCallTime > dtpAllotedTime Then
'       Call doMsgDisplay("ASSL2014", "Allotted Time", "Registration Time")
'       Cancel = True
'       Exit Sub
'    End If
'End If
End Sub

Private Sub dtpAttendedTime_KeyDown(KeyCode As Integer, Shift As Integer)
     Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub dtpCallCompletedTime_KeyDown(KeyCode As Integer, Shift As Integer)
     Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub dtpCallDate_KeyDown(KeyCode As Integer, Shift As Integer)
     Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub dtpCallDate_LostFocus()
Dim dtAllotted As Date
If Trim(txtAllottedOn) <> "" Then dtAllotted = txtAllottedOn

    If Trim(txtAllottedOn) <> "" Then
       If doDateValidate(dtpCallDate, txtAllottedOn) Then
          Call doMsgDisplay("ASSL2021", "Registration Date", "Allotted Date")
          If txtAllottedOn.Enabled = True Then txtAllottedOn.SetFocus
          Exit Sub
       End If
       
       If dtpCallDate = dtAllotted And Format(dtpCallTime, "hh:mm") > Format(dtpAllotedTime, "hh:mm") Then
          Call doMsgDisplay("ASSL2021", "Registration Time", "Allotted Time")
          If txtAllottedOn.Enabled = True Then txtAllottedOn.SetFocus
          Exit Sub
       End If
    End If
End Sub

Private Sub dtpCallTime_KeyDown(KeyCode As Integer, Shift As Integer)
     Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub dtpCallTime_LostFocus()
Dim dtAllotted As Date
    If Trim(txtAllottedOn) <> "" Then
       dtAllotted = txtAllottedOn
           
        If dtpCallDate = dtAllotted And Format(dtpCallTime, "hh:mm") > Format(dtpAllotedTime, "hh:mm") Then
           Call doMsgDisplay("ASSL2021", "Registration Time", "Allotted Time")
           If dtpAllotedTime.Enabled = True Then dtpAllotedTime.SetFocus
           Exit Sub
        End If
    End If
End Sub

Private Sub DTPReplaceDt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub DTPStandbydt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub Form_Load()
    Call doFormSettings(Me)
    Call doGridSet
    Call doMcGridSet
    Call doLoadList
    Call doExecuteQry
    Call doLoadListview(0)
    Call doInitializeCntrls
End Sub

Private Function doInitializeCntrls()
    cmdAttDate.Width = 255
    cmdAttDate.Height = 285
    cmdAttDate.Caption = "...."
    
    cmdComDate.Width = 255
    cmdComDate.Height = 285
    cmdComDate.Caption = "...."
    
    cmdAllotedOn.Width = 255
    cmdAllotedOn.Height = 285
    cmdAllotedOn.Caption = "...."
    
    dtpCallDate.CustomFormat = glblDateFormat
    dtpCallDate.MaxDate = glblServerDate
    dtpCallDate = glblServerDate
    dtpCallTime.Format = dtpTime
    dtpCallTime = Format(glblServerTime, glblDtTimeFormat)
    
    dtpAllotedTime.Format = dtpTime
    dtpAllotedTime = Format(glblServerTime, glblDtTimeFormat)

    dtpAttendedTime.Format = dtpTime
    dtpAttendedTime = Format(glblServerTime, glblDtTimeFormat)
    
    dtpCallCompletedTime.Format = dtpTime
    dtpCallCompletedTime = Format(glblServerTime, glblDtTimeFormat)
        
    cboCallStatus.ListIndex = -1
    cboPendingReason.ListIndex = -1
    cboStandbyDtl.ListIndex = -1
    cboReplacegiven.ListIndex = -1
    
End Function

Private Function doExecuteQry()
Dim strsql As String

    strsql = " Select  a.T_CustCode,a.T_CustName,a.T_CustArea,a.D_RegDate,a.DT_RegTime," & _
             " a.T_RegNo,a.T_EngineerCode,a.D_CompletedDate,a.T_CallStatus,a.T_cancelflag," & _
             " b.T_EngineerName as EngName,a.T_ProblemReported ,a.B_EngAlloted " & _
             " From Tbl_CallHeader as a, Tbl_Engineer as b  Where " & _
             " a.T_EngineerCode = b.T_EngineerCode  AND ((a.T_CallStatus = 'Pending') OR " & _
             " (a.T_CallStatus = 'Completed' AND a.D_RegDate > " & glblDateConnect & Format(DateAdd("m", -1, glblServerDate), glblDateFormat) & glblDateConnect & ")" & _
             " OR (a.T_CallStatus = 'Partially Closed'))   order by a.T_CustName"
    strsql = strsql & " UNION "
    strsql = strsql & " Select  T_CustCode,T_CustName,T_CustArea,D_RegDate,DT_RegTime," & _
             " T_RegNo,T_EngineerCode,D_CompletedDate,T_CallStatus,T_cancelflag,'' as EngName, " & _
             " T_ProblemReported ,a.B_EngAlloted  From Tbl_CallHeader as a  Where (T_EngineerCode ='' OR T_EngineerCode Is Null)  AND " & _
             " ((T_CallStatus = 'Pending') OR (T_CallStatus = 'Completed' AND  " & _
             " D_RegDate > " & glblDateConnect & Format(DateAdd("m", -1, glblServerDate), glblDateFormat) & glblDateConnect & ")" & _
             " OR (T_CallStatus = 'Partially Closed'))     order by a.T_CustName"
    
    Set adrsRecord = Nothing
    
    Call doSqlSelect(strsql, adrsRecord)
    If adrsRecord.RecordCount > 0 Then
       adrsRecord.Filter = "T_CallStatus = 'Pending' And T_cancelflag ='A' "
       lblCount(0) = adrsRecord.RecordCount
       
       adrsRecord.Filter = ""
       adrsRecord.Filter = "T_CallStatus = 'Completed' And T_cancelflag ='A' AND D_RegDate > " & glblDateConnect & Format(DateAdd("m", -1, glblServerDate), glblDateFormat) & glblDateConnect & " "
       lblCount(1) = adrsRecord.RecordCount
       
       adrsRecord.Filter = ""
       adrsRecord.Filter = "T_cancelflag = 'C' "
       lblCount(2) = adrsRecord.RecordCount
       
       adrsRecord.Filter = ""
       adrsRecord.Filter = "T_CallStatus = 'Partially Closed' And T_cancelflag ='A' "
       lblCount(3) = adrsRecord.RecordCount
       
       adrsRecord.Filter = ""
       adrsRecord.Filter = "T_CallStatus = 'Pending'  And T_cancelflag ='A' And B_EngAlloted = 0   "
       lblCount(4) = adrsRecord.RecordCount
    Else
       lblCount(0) = 0
       lblCount(1) = 0
       lblCount(2) = 0
       lblCount(3) = 0
       lblCount(4) = 0
    End If

End Function

Private Function doSearchRecord()
Dim strsql As String

    strsql = " Select  a.T_CustCode,a.T_CustName,a.T_CustArea,a.D_RegDate,a.DT_RegTime," & _
             " a.T_RegNo,a.T_EngineerCode,a.D_CompletedDate,a.T_CallStatus,a.T_cancelflag," & _
             " b.T_EngineerName as EngName,a.T_ProblemReported,a.B_EngAlloted   From Tbl_CallHeader as a, Tbl_Engineer as b  " & _
             " Where  a.T_EngineerCode = b.T_EngineerCode    "
        If Trim(txtCustomer(0)) <> "" And Trim(txtCustomer(0)) <> "0" Then
           strsql = strsql & " And a.T_CustName like '" & Trim(txtCustomer(0)) & "%' "
        End If
        
        If Trim(txtCustomer(1)) <> "" Then
           strsql = strsql & " And a.T_RegNo like '" & Trim(txtCustomer(1)) & "%' "
        End If
        
        If Trim(txtCustomer(2)) <> "" Then
           strsql = strsql & " And a.D_RegDate = " & glblDateConnect & Format(txtCustomer(2), glblDateFormat) & glblDateConnect & ""
        End If
           
        If Trim(txtCustomer(3)) <> "" Then
           strsql = strsql & " And b.T_EngineerName like '" & Trim(txtCustomer(3)) & "%' "
        End If
        strsql = strsql & "  order by a.T_CustName"
    
    If Trim(txtCustomer(3)) = "" Then
        strsql = strsql & " UNION "
        strsql = strsql & " Select  T_CustCode,T_CustName,T_CustArea,D_RegDate,DT_RegTime," & _
                 " T_RegNo,T_EngineerCode,D_CompletedDate,T_CallStatus,T_cancelflag,'' as EngName ,T_ProblemReported, B_EngAlloted  " & _
                 " From Tbl_CallHeader  Where (T_EngineerCode ='' OR T_EngineerCode Is Null) "
             
        If Trim(txtCustomer(0)) <> "" And Trim(txtCustomer(0)) <> "0" Then
           strsql = strsql & " And T_CustName like '" & Trim(txtCustomer(0)) & "%' "
        End If
        
        If Trim(txtCustomer(1)) <> "" Then
           strsql = strsql & " And T_RegNo like '" & Trim(txtCustomer(1)) & "%' "
        End If
        
        If Trim(txtCustomer(2)) <> "" Then
           strsql = strsql & " And D_RegDate = " & glblDateConnect & Format(txtCustomer(2), glblDateFormat) & glblDateConnect & ""
        End If
        
        strsql = strsql & "  order by T_CustName"
             
    End If
    
    Set adrsRecord = Nothing
    
    Call doSqlSelect(strsql, adrsRecord)
    If adrsRecord.RecordCount > 0 Then
       adrsRecord.Filter = "T_CallStatus = 'Pending' And T_cancelflag ='A' "
       lblCount(0) = adrsRecord.RecordCount
       
       adrsRecord.Filter = ""
       adrsRecord.Filter = "T_CallStatus = 'Completed' And T_cancelflag ='A' AND D_RegDate > " & glblDateConnect & Format(DateAdd("m", -1, glblServerDate), glblDateFormat) & glblDateConnect & " "
       lblCount(1) = adrsRecord.RecordCount
       
       adrsRecord.Filter = ""
       adrsRecord.Filter = "T_cancelflag = 'C' "
       lblCount(2) = adrsRecord.RecordCount
       
       adrsRecord.Filter = ""
       adrsRecord.Filter = "T_CallStatus = 'Partially Closed' And T_cancelflag ='A' "
       lblCount(3) = adrsRecord.RecordCount
       
       adrsRecord.Filter = ""
       adrsRecord.Filter = "T_CallStatus = 'Pending' And T_cancelflag ='A' And B_EngAlloted =0 "
       lblCount(4) = adrsRecord.RecordCount
       
    Else
       lblCount(0) = 0
       lblCount(1) = 0
       lblCount(2) = 0
       lblCount(3) = 0
       lblCount(4) = 0
    End If

End Function

Private Function doLoadListview(Index As Integer)
Dim lstItem As ListItem
    lvwCallHandling.ListItems.Clear
    adrsRecord.Filter = ""
    
    If Index = 0 Then adrsRecord.Filter = "T_CallStatus = 'Pending' And T_cancelflag ='A' "
    If Index = 1 Then adrsRecord.Filter = "T_CallStatus = 'Completed' And T_cancelflag ='A' AND D_RegDate > " & glblDateConnect & Format(DateAdd("m", -1, glblServerDate), glblDateFormat) & glblDateConnect & " "
    If Index = 2 Then adrsRecord.Filter = "T_cancelflag = 'C' "
    If Index = 3 Then adrsRecord.Filter = "T_CallStatus = 'Partially Closed' And T_cancelflag ='A' "
    If Index = 4 Then adrsRecord.Filter = "T_CallStatus = 'Pending' And T_cancelflag ='A' AND EngName ='' "
    
    If adrsRecord.RecordCount > 0 Then
       adrsRecord.MoveFirst
       Do Until adrsRecord.EOF
          With lvwCallHandling
               Set lstItem = .ListItems.Add(, , adrsRecord.AbsolutePosition)
               If Not IsNull(adrsRecord("T_CustName")) Then lstItem.SubItems(1) = adrsRecord("T_CustName")
               If Not IsNull(adrsRecord("T_CustArea")) Then lstItem.SubItems(2) = adrsRecord("T_CustArea")
               If Not IsNull(adrsRecord("T_RegNo")) Then lstItem.SubItems(3) = adrsRecord("T_RegNo")
               If Not IsNull(adrsRecord("D_RegDate")) Then lstItem.SubItems(4) = Format(adrsRecord("D_RegDate"), "dd-MMM-yy")
               If Not IsNull(adrsRecord("DT_RegTime")) Then lstItem.SubItems(5) = adrsRecord("DT_RegTime")
               
               If Not IsNull(adrsRecord("EngName")) Then lstItem.SubItems(6) = adrsRecord("EngName")
               If Not IsNull(adrsRecord("T_ProblemReported")) Then lstItem.SubItems(7) = adrsRecord("T_ProblemReported")
               If Not IsNull(adrsRecord("D_CompletedDate")) And Index <> 0 Then lstItem.SubItems(8) = Format(adrsRecord("D_CompletedDate"), "dd-MMM-yy")
               adrsRecord.MoveNext
               
          End With
       Loop
'    Else
'       Call doMsgDisplay("ASSL2006")
    End If
    
    Set lstItem = Nothing
    

End Function

Private Function doLoadList()
Dim adrsPayMode As New ADODB.Recordset
Dim adrsSerType As New ADODB.Recordset
Dim adrsFrequency As New ADODB.Recordset
Dim strsql As String

'    Call doDataListAdd(adrsPayMode, cboModeOfPayment, "Type")
       
    Call doUserListadd(cboStatus, "Warranty", "AMC", "Out Of Warranty", "Out Of AMC", "OTHERS")
    Call doUserListadd(cboCallType, "Breakdown Calls-Percall", "Breakdown Calls-Actual", "Installation Calls", "Preventive Maintenance", "Other Calls")
    Call doUserListadd(cboCity, "In City", "Out City")
    Call doUserListadd(cboPriority, "ASAP", "High", "Mid", "Low")
    Call doUserListadd(cboCallStatus, "Completed", "Partially Closed", "Pending")
    Call doUserListadd(cboSlaType, "Std Agreement", "24X7 Agreement")
    Call doUserListadd(cboPendingReason, "Pending For Spares", "Pending For Assistance", "Pending For Others", "Customer Not Available")
    Call doUserListadd(cboStandbyDtl, "Yes", "No")
    Call doUserListadd(cboProdCat(0), "Machine", "Peripheral", "Software", "Network")
'    Call doUserListadd(cboProdCat(1), "Machine", "Peripheral", "Software")
'    Call doUserListadd(cboProdCat(2), "Machine", "Peripheral", "Software")
'    Call doUserListadd(cboProdCat(3), "Machine", "Peripheral", "Software")
    Call doUserListadd(cboReplacegiven, "Yes", "No")
    Call doUserListadd(cboRepair, "Yes", "No")
'    cboCustType.ListIndex = 0
'    cboSLAType.ListIndex = 0

End Function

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
     .Cols = 6
     
     For iLoop = 0 To 5
         .Col = iLoop
         .CellBackColor = RGB(255, 255, 200)
         .CellForeColor = RGB(132, 0, 0)
         .CellFontBold = True
         .CellAlignment = flexAlignCenterCenter
     Next
     .Col = 0
     .ColWidth(0) = 1300
     .Text = "Call Slip No"
     
     .Col = 1
     .ColWidth(1) = 1600
     .Text = "Attended Date"
         
     .Col = 2
     .ColWidth(2) = 1600
     .Text = "Attended Time"
     
     .Col = 3
     .ColWidth(3) = 2500
     .Text = "Pending Reason"
             
     .Col = 4
     .ColWidth(4) = 2000
     .Text = "Engineer"
     
     .Col = 5
     .ColWidth(5) = 1700
     .Text = "Item Requested"
     
End With
End Sub

Private Sub doMcGridSet()
Dim iLoop As Integer
With msfMcDtl
     .Clear
     .BackColor = udtscreenInfo.lvwBackColor
     .GridLinesFixed = flexGridFlat
     .Font = glblFontName
     .Rows = 2
     .row = 0
     .RowHeight(0) = 400
     .Cols = 18
     
     For iLoop = 0 To 17
         .Col = iLoop
         .CellBackColor = RGB(255, 255, 200)
         .CellForeColor = RGB(132, 0, 0)
         .CellFontBold = True
         .CellAlignment = flexAlignCenterCenter
     Next
     .Col = 0
     .ColWidth(0) = 500
     .Text = ""
     
     .Col = 1
     .ColWidth(1) = 1500
     .Text = "M/C Type"
     
     .Col = 2
     .ColWidth(2) = 1500
     .Text = "Make"
         
     .Col = 3
     .ColWidth(3) = 2500
     .Text = "Model"
     
     .Col = 4
     .ColWidth(4) = 2500
     .Text = "Configuration"
             
     .Col = 5
     .ColWidth(5) = 1500
     .Text = "Inst.Area"
             
     .Col = 6
     .ColWidth(6) = 1500
     .Text = "Inst.Dept."
        
     .Col = 7
     .ColWidth(7) = 2500
     .Text = "Inst.Address"
   
     .Col = 8
     .ColWidth(8) = 2000
     .Text = "M/C Number"
           
     .Col = 9
     .ColWidth(9) = 2000
     .Text = "M/C Status"
     
     .Col = 10
     .ColWidth(10) = 2000
     .Text = "SLA Type"
     
     .Col = 11
     .ColWidth(11) = 0
     .Text = "SLA Dtl."
     
     .Col = 12
     .ColWidth(12) = 0
     .Text = "P.M. Frequency"
     
     .Col = 13
     .ColWidth(13) = 2000
     .Text = "City"
     
     .Col = 14
     .ColWidth(14) = 2000
     .Text = "Expiry Date"
     
     .Col = 15
     .ColWidth(15) = 1500
     .Text = "Service Type"
     
     .Col = 16
     .ColWidth(16) = 1200
     .Text = "Response"
     
     .Col = 17
     .ColWidth(17) = 1200
     .Text = "Resolution"
     
End With
End Sub

Private Sub imgHelpCustomer_Click()
    If strMode = "INSERT" Then Call doSelCustomer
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

Private Function doSelMake(blnFlag As Boolean, Index As Integer)
Dim strsql As String
    strsql = " Select T_VendorName,N_Recordid FROM Tbl_Vendor Order By T_VendorName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Make List", Replace(Trim(txtMake(Index)), "'", "''"), blnFlag)
    txtMake(Index) = strSelName
    txtMake(Index).Tag = strSelCode
End Function

Private Sub imgHelpEngArea_Click(Index As Integer)
    Call doSelengarea(True, Index)
    txtEngName(Index) = ""
    lblAllotEng(Index).Tag = ""
End Sub

Private Function doSelengarea(blnFlag As Boolean, Index As Integer)
Dim strsql As String

strsql = " Select  T_AName,T_sourceid  From tbl_Area  Order by T_AName"

Call frmLstVew.dolvwcommonadd(strsql, "Area List", Replace(Trim(txtEngArea(Index)), "'", "''"), blnFlag)
     txtEngArea(Index) = strSelName
     lblEngArea(Index).Tag = strSelCode
    
End Function

Private Sub imgHelpEngineer_Click()
    Call doselengineer(True)
End Sub

Private Function doselengineer(blnFlag As Boolean)
Dim strsql As String

strsql = " Select  T_EngineerName,T_EngineerCode  From Tbl_Engineer Where T_sourceid='" & udtsourceInfo.strSourceID & "' and T_isonjob ='A' Order by T_EngineerName"
     
Call frmLstVew.dolvwcommonadd(strsql, "Engineer List", Replace(Trim(txtEngineer), "'", "''"), blnFlag)
    txtEngineer = strSelName
    lblEngineer.Tag = strSelCode
End Function

Private Function doSelAttEngineer(blnFlag As Boolean, Index As Integer)
Dim strsql As String
strsql = " Select  T_EngineerName,T_EngineerCode  From Tbl_Engineer Where T_sourceid='" & lblEngArea(Index).Tag & "' and T_isonjob ='A'  Order by T_EngineerName"

Call frmLstVew.dolvwcommonadd(strsql, "Engineer List", Replace(Trim(txtEngName(Index)), "'", "''"), blnFlag)
    txtEngName(Index) = strSelName
    lblAllotEng(Index).Tag = strSelCode
End Function


Private Sub imgHelpEngName_Click(Index As Integer)
    If Trim(txtEngArea(Index)) <> "" Then
       Call doSelAttEngineer(True, Index)
    Else
       Call doMsgDisplay("ASSL2025", "Engineer Area")
       If txtEngArea(Index).Enabled = True Then txtEngArea(Index).SetFocus
    End If
End Sub

'
'Private Function doSelAttEngineer(blnFlag As Boolean)
'Dim strSql As String
'
'strSql = " Select  T_EngineerName,T_EngineerCode  From Tbl_Engineer  Order by T_EngineerName"
'
'Call frmLstVew.dolvwcommonadd(strSql, "Engineer List", Replace(Trim(txtEngineer), "'", "''"), blnFlag)
'    txtEngineer = strSelName
'    lblEngineer.tag = strSelCode
'End Function

Private Sub imgHelpMake_Click(Index As Integer)
    If Index = 1 And cboStandbyDtl.ListIndex = 1 Then Exit Sub
    If Index = 2 And cboReplacegiven.ListIndex = 1 Then Exit Sub
    Call doSelMake(True, Index)
End Sub

Private Sub imgHelpModel_Click(Index As Integer)
    If Index = 1 And cboStandbyDtl.ListIndex = 1 Then Exit Sub
    If Index = 2 And cboReplacegiven.ListIndex = 1 Then Exit Sub
    Call doSelModel(True, Index)
End Sub

Private Function doSelModel(blnFlag As Boolean, Index As Integer)
Dim strsql As String

    If Trim(txtProdType(Index)) = "" Then
       Call doMsgDisplay("ASSL2010", "Product Type")
       If txtProdType(Index).Enabled = True Then txtProdType(Index).SetFocus
       Exit Function
    ElseIf Trim(txtMake(Index)) = "" Then
       Call doMsgDisplay("ASSL2010", "Product Make")
       Exit Function
    End If
    
    strsql = " Select t_machinemodelname,N_recordid FROM Tbl_machine_model Where " & _
             " t_mtype ='" & Trim(txtProdType(Index)) & "' And t_vendorname ='" & Trim(txtMake(Index)) & "' " & _
             " Order By t_machinemodelname "
            
    Call frmLstVew.dolvwcommonadd(strsql, "Department List", Replace(Trim(txtModel(Index)), "'", "''"), blnFlag)
    txtModel(Index) = strSelName
    txtModel(Index).Tag = strSelCode
    
End Function

Private Sub imgHelpPrdType_Click(Index As Integer)
    If Index = 1 And cboStandbyDtl.ListIndex = 1 Then Exit Sub
    If Index = 2 And cboReplacegiven.ListIndex = 1 Then Exit Sub
    Call doSelType(True, Index)
End Sub

Private Function doSelType(blnFlag As Boolean, Index As Integer)
Dim strsql As String

    If cboProdCat(Index) = "" Then
       Call doMsgDisplay("ASSL2010", "Product Category")
       If cboProdCat(Index).Enabled = True Then cboProdCat(Index).SetFocus
       Exit Function
    End If

    strsql = " Select T_MType,N_recordid FROM Tbl_Machine_Type "
      
    If cboProdCat(Index).ListIndex = 0 Then strsql = strsql & "  Where T_Flag ='M'"
    
    If cboProdCat(Index).ListIndex = 1 Then strsql = strsql & "  Where T_Flag ='P'"
    
    If cboProdCat(Index).ListIndex = 2 Then strsql = strsql & "  Where T_Flag ='S'"
    
    If cboProdCat(Index).ListIndex = 3 Then strsql = strsql & "  Where T_Flag ='N'"
      
    strsql = strsql & "  Order By T_MType "
      
    Call frmLstVew.dolvwcommonadd(strsql, "M/C Type List", Replace(Trim(txtProdType(Index)), "'", "''"), blnFlag)
    txtProdType(Index) = strSelName
    txtProdType(Index).Tag = strSelCode
    
End Function

Private Sub imgHelpProblem_Click()
    Call doSelProblem(True)
    txtDesc = strSelName
End Sub

Private Function doSelProblem(blnFlag As Boolean)
Dim strsql As String
    strsql = "Select T_Problem_Desc,N_Problem_Code From Tbl_Prob_Desc_Master "
    Call frmLstVew.dolvwcommonadd(strsql, "Problem List", Replace(Trim(txtProblem), "'", "''"), blnFlag)
    txtProblem = strSelName
    lblProblem.Tag = strSelCode
End Function


Private Sub imgHelpSerType_Click()
    Call doSelSerType(True)
End Sub

Private Function doSelSerType(blnFlag As Boolean)
Dim strsql As String

    strsql = "Select T_Servicetype,N_recordid From tbl_ServiceType "
    Call frmLstVew.dolvwcommonadd(strsql, "Service Type List", Replace(Trim(txtSerType), "'", "''"), blnFlag)
    txtSerType = strSelName
    txtSerType.Tag = strSelCode
End Function


Private Sub lstCommon_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
    lstCommon.SortKey = ColumnHeader.Index - 1
    'Set Sorted to True to sort the list.
    lstCommon.Sorted = True
End Sub

Private Sub lstCommon_DblClick()
    If lstCommon.SelectedItem Is Nothing Then Exit Sub
    msfMcDtl.Rows = 1
    If cboCallType.ListIndex = 1 Or cboCallType.ListIndex = 3 Or cboCallType.ListIndex = 4 Then
       txtCustomerName = lstCommon.SelectedItem
       txtDept = lstCommon.SelectedItem.SubItems(1)
       txtAreaName = lstCommon.SelectedItem.SubItems(2)
       
       lblCustName.Tag = lstCommon.SelectedItem.SubItems(3)
       lblDept.Tag = lstCommon.SelectedItem.SubItems(4)
       lblArea.Tag = lstCommon.SelectedItem.SubItems(5)
        
       Call doLoadMacDtls
       fraMcDtl.Visible = True
    ElseIf cboCallType.ListIndex = 2 Then
       txtCustomerName = lstCommon.SelectedItem
       txtDept = lstCommon.SelectedItem.SubItems(1)
       txtAreaName = lstCommon.SelectedItem.SubItems(2)
       
       lblCustName.Tag = lstCommon.SelectedItem.SubItems(3)
       lblDept.Tag = lstCommon.SelectedItem.SubItems(4)
       lblArea.Tag = lstCommon.SelectedItem.SubItems(5)
    End If
    
End Sub

Private Function doLoadMacDtls()
Dim adrsMcdtls As New ADODB.Recordset
Dim adrsSundtls As New ADODB.Recordset
Dim strsql As String
Dim iLoop As Integer
    strsql = " Select a.N_recordid,a.T_CustCode,a.T_AreaCode,a.T_DeptCode,a.T_DeptName,a.T_SLAType," & _
             " a.T_SLARemarks,a.T_PMFrequency,a.T_response,a.T_resolution,b.N_ICConfigNo as ConfigNo ," & _
             " d.T_machinemodelname,b.T_MachineNumber," & _
             " b.T_AreaCode,b.T_Address as CustAdd,b.D_WarrantyEndDate  as EndDate, " & _
             " b.T_ConfigDetails as config,b.T_conflag,c.T_AreaName,c.T_CityFlag," & _
             " d.t_vendorname,d.t_mtype,'INS' as TRAN  From Tbl_installation as a," & _
             " Tbl_installation_OldConfiguration as b, tbl_CustArea as c, " & _
             " Tbl_machine_model as d   Where  a.N_recordid = b.N_recordid  AND  " & _
             " b.T_AreaCode = c.T_AreaCode AND b.T_conflag ='N' AND " & _
             " b.T_machinemodel = d.n_recordid AND a.T_CustCode ='" & lblCustName.Tag & "' " & _
             " AND a.T_AreaCode = '" & lblArea.Tag & "'  And a.T_DeptCode ='" & lblDept.Tag & "' "
    If Trim(txtSearchArea) <> "" Then strsql = strsql & " AND  c.T_AreaName like '" & Trim(txtSearchArea) & "%' "
             
    strsql = strsql & "  UNION  "
    
    strsql = strsql & " Select a.N_recordid,a.T_CustCode,a.T_AreaCode,a.T_DeptCode,a.T_DeptName,a.T_SLAType," & _
             " a.T_SLARemarks,a.T_PMFrequency,a.T_response,a.T_resolution,b.N_AmcConfigSNo as ConfigNo," & _
             " d.T_machinemodelname,b.T_MachineNumber," & _
             " b.T_AreaCode,b.T_CustAddr as CustAdd,a.D_AMCExpiryDate  as EndDate," & _
             " b.T_Configuration as config,b.T_conflag,c.T_AreaName,c.T_CityFlag," & _
             " d.t_vendorname,d.t_mtype,'AMC' as TRAN From  Tbl_Amc_Header as a,Tbl_Amc_Detail as b," & _
             " tbl_CustArea as c, Tbl_machine_model as d   " & _
             " Where  a.N_recordid = b.N_recordid  AND  b.T_AreaCode = c.T_AreaCode  " & _
             " AND b.T_conflag ='N' AND b.T_machinemodel = d.n_recordid AND " & _
             " a.T_CustCode ='" & lblCustName.Tag & "' AND a.T_AreaCode = '" & lblArea.Tag & "'" & _
             " And a.T_DeptCode ='" & lblDept.Tag & "' "
    If Trim(txtSearchArea) <> "" Then strsql = strsql & " AND  c.T_AreaName like '" & Trim(txtSearchArea) & "%' "
    strsql = strsql & " Order By EndDate Desc"
    
    Call doSqlSelect(strsql, adrsMcdtls)

    msfMcDtl.Rows = 1
    If adrsMcdtls.RecordCount > 0 Then
       adrsMcdtls.MoveFirst
       For iLoop = 1 To adrsMcdtls.RecordCount
           msfMcDtl.Rows = msfMcDtl.Rows + 1
           With msfMcDtl
                .TextMatrix(iLoop, 0) = "R"
                If adrsMcdtls("t_mtype") <> "" Then .TextMatrix(iLoop, 1) = adrsMcdtls("t_mtype")
                If adrsMcdtls("t_vendorname") <> "" Then .TextMatrix(iLoop, 2) = adrsMcdtls("t_vendorname")
                If adrsMcdtls("T_machinemodelname") <> "" Then
                   .TextMatrix(iLoop, 3) = adrsMcdtls("T_machinemodelname")
                   If UCase(adrsMcdtls("t_vendorname")) = "SUN" And adrsMcdtls("TRAN") = "INS" Then
                      strsql = " Select T_ServiceType  FROM  tbl_Installation_Sun  WHERE  " & _
                               " N_ICConfigNo = " & adrsMcdtls("ConfigNo") & "  AND  " & _
                               " n_recordid = " & adrsMcdtls("N_recordid") & "  AND  " & _
                               " " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " " & _
                               " BetWeen  D_WarrantyStDate  AND  D_WarrantyEndDate   "

                       Call doSqlSelect(strsql, adrsSundtls)
                       If adrsSundtls.RecordCount > 0 Then
                          If adrsSundtls("T_ServiceType") <> "" Then .TextMatrix(iLoop, 15) = adrsSundtls("T_ServiceType")
                       End If
                   ElseIf UCase(adrsMcdtls("T_machinemodelname")) = "SUN" And adrsMcdtls("TRAN") = "AMC" Then
                      strsql = " Select T_ServiceType  FROM  tbl_Amc_Sun  WHERE  " & _
                               " N_AmcConfigSNo = " & adrsMcdtls("ConfigNo") & "  AND  " & _
                               " n_recordid = " & adrsMcdtls("N_recordid") & "  AND  " & _
                               " " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " " & _
                               " BetWeen  D_AMCStartDate  AND  AMCExpiryDate   "

                      Call doSqlSelect(strsql, adrsSundtls)
                      If adrsSundtls.RecordCount > 0 Then
                         If adrsSundtls("T_ServiceType") <> "" Then .TextMatrix(iLoop, 15) = adrsSundtls("T_ServiceType")
                      End If
                   End If
                End If
                If adrsMcdtls("config") <> "" Then .TextMatrix(iLoop, 4) = adrsMcdtls("config")
                If adrsMcdtls("T_AreaName") <> "" Then .TextMatrix(iLoop, 5) = adrsMcdtls("T_AreaName")
                If adrsMcdtls("T_DeptName") <> "" Then .TextMatrix(iLoop, 6) = adrsMcdtls("T_DeptName")
                If adrsMcdtls("CustAdd") <> "" Then .TextMatrix(iLoop, 7) = adrsMcdtls("CustAdd")
                If adrsMcdtls("T_MachineNumber") <> "" Then .TextMatrix(iLoop, 8) = adrsMcdtls("T_MachineNumber")
                
                If adrsMcdtls("enddate") <> "" Then
                   If doDateValidate(glblServerDate, adrsMcdtls("enddate")) = True Then
                      If adrsMcdtls("TRAN") = "INS" Then .TextMatrix(iLoop, 9) = cboStatus.List(2)
                      If adrsMcdtls("TRAN") = "AMC" Then .TextMatrix(iLoop, 9) = cboStatus.List(3)
                   Else
                      If adrsMcdtls("TRAN") = "INS" Then .TextMatrix(iLoop, 9) = cboStatus.List(0)
                      If adrsMcdtls("TRAN") = "AMC" Then .TextMatrix(iLoop, 9) = cboStatus.List(1)
                   End If
                End If
                
'                .TextMatrix(iLoop, 9) = Status
                If adrsMcdtls("T_SLAType") <> "" Then
                   If adrsMcdtls("T_SLAType") = "N" Then
                      .TextMatrix(iLoop, 10) = cboSlaType.List(0)
                   ElseIf adrsMcdtls("T_SLAType") = "S" Then
                      .TextMatrix(iLoop, 10) = cboSlaType.List(1)
                   End If
                End If
                If adrsMcdtls("T_SLARemarks") <> "" Then .TextMatrix(iLoop, 11) = adrsMcdtls("T_SLARemarks")
                If adrsMcdtls("T_PMFrequency") <> "" Then .TextMatrix(iLoop, 12) = adrsMcdtls("T_PMFrequency")
                If adrsMcdtls("T_CityFlag") <> "" Then
                   If adrsMcdtls("T_CityFlag") = "I" Then
                      .TextMatrix(iLoop, 13) = cboCity.List(0)
                   ElseIf adrsMcdtls("T_CityFlag") = "O" Then
                      .TextMatrix(iLoop, 13) = cboCity.List(1)
                   End If
                End If
'                If adrsMcdtls("TRAN") <> "" Then .TextMatrix(iLoop, 14) = adrsMcdtls("TRAN")
                If adrsMcdtls("enddate") <> "" Then .TextMatrix(iLoop, 14) = Format(adrsMcdtls("enddate"), glblDateFormat)
                
                If adrsMcdtls("T_response") <> "" Then .TextMatrix(iLoop, 16) = adrsMcdtls("T_response")
                If adrsMcdtls("T_resolution") <> "" Then .TextMatrix(iLoop, 17) = adrsMcdtls("T_resolution")
                
           End With
           adrsMcdtls.MoveNext
       Next iLoop
       msfMcDtl.Rows = msfMcDtl.Rows + 1
       msfMcDtl.TextMatrix(iLoop, 0) = "R"
       msfMcDtl.TextMatrix(iLoop, 4) = "UnKnown Configuration"
    Else
       msfMcDtl.Rows = msfMcDtl.Rows + 1
       msfMcDtl.TextMatrix(iLoop, 0) = "R"
       msfMcDtl.TextMatrix(1, 4) = "UnKnown Configuration"
    End If
    
End Function

Private Sub lvwCallHandling_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
   lvwCallHandling.SortKey = ColumnHeader.Index - 1
   'Set Sorted to True to sort the list.
   lvwCallHandling.Sorted = True
End Sub

Private Sub lvwCallHandling_DblClick()
    Call cmdAction_Click(3)
End Sub

Private Sub mnvAllotted_DateClick(ByVal DateClicked As Date)
    txtAllottedOn = Format(mnvAllotted.Value, glblDateFormat)
    mnvAllotted.Visible = False
    If txtAllottedOn.Enabled = True Then txtAllottedOn.SetFocus
End Sub

Private Sub mnvAttdate_DateClick(ByVal DateClicked As Date)
    txtAttDate = Format(mnvAttdate.Value, glblDateFormat)
    mnvAttdate.Visible = False
    If txtAttDate.Enabled = True Then txtAttDate.SetFocus
End Sub

Private Sub mnvCompDate_DateClick(ByVal DateClicked As Date)
    txtCompleted = Format(mnvCompDate.Value, glblDateFormat)
    mnvCompDate.Visible = False
End Sub

Private Sub msfMcDtl_DblClick()
Dim strMsg As String
    If msfMcDtl.row > 0 Then
       lblResponse = ""
       lblResolution = ""
       Call doAssignDtls
       If msfMcDtl.TextMatrix(msfMcDtl.row, 4) = "UnKnown Configuration" Then
          Call doEnable(True)
          txtCustomerName.Enabled = False
          txtDept.Enabled = False
          txtAreaName.Enabled = False
       Else
          Call doEnable(False)
       End If
       fraMcDtl.Visible = False
       If msfMcDtl.TextMatrix(msfMcDtl.row, 11) <> "" Or Val(msfMcDtl.TextMatrix(msfMcDtl.row, 16)) <> 0 Or Val(msfMcDtl.TextMatrix(msfMcDtl.row, 17)) <> 0 Then
          'MsgBox ("SLA Remarks :-  " & msfMcDtl.TextMatrix(msfMcDtl.Row, 11) & vbCrLf & " Response :-  " & msfMcDtl.TextMatrix(msfMcDtl.Row, 16) & vbCrLf & " Response :-  " & msfMcDtl.TextMatrix(msfMcDtl.Row, 17)), vbInformation, "CSMS"
          strMsg = "Response :-  " & msfMcDtl.TextMatrix(msfMcDtl.row, 16) & "Hrs" & "   " & " Resolution :-  " & msfMcDtl.TextMatrix(msfMcDtl.row, 17) & "Hrs" & vbCrLf & " SLA Remarks :-  " & msfMcDtl.TextMatrix(msfMcDtl.row, 11)
          'Call msgCsms(strMsg, , 3)
       End If
       If txtProblem.Enabled = True Then txtProblem.SetFocus
    End If
End Sub

Private Function doAssignDtls()
    txtAddress = msfMcDtl.TextMatrix(msfMcDtl.row, 7)
''  cboProdCat(0) = msfMcDtl.TextMatrix(msfMcDtl.Row, 7)
    txtMake(0) = msfMcDtl.TextMatrix(msfMcDtl.row, 2)
    txtProdType(0) = msfMcDtl.TextMatrix(msfMcDtl.row, 1)
    txtModel(0) = msfMcDtl.TextMatrix(msfMcDtl.row, 3)
    txtConfig = msfMcDtl.TextMatrix(msfMcDtl.row, 4)
    If msfMcDtl.TextMatrix(msfMcDtl.row, 10) <> "" Then
       cboSlaType = msfMcDtl.TextMatrix(msfMcDtl.row, 10)
    Else
       cboSlaType.ListIndex = -1
    End If
    If msfMcDtl.TextMatrix(msfMcDtl.row, 13) <> "" Then
       cboCity = msfMcDtl.TextMatrix(msfMcDtl.row, 13)
    Else
       cboCity.ListIndex = -1
    End If
    
    If msfMcDtl.TextMatrix(msfMcDtl.row, 9) <> "" Then
       cboStatus = msfMcDtl.TextMatrix(msfMcDtl.row, 9)
    Else
       cboStatus.ListIndex = -1
    End If
   
    txtSlaRemarks = msfMcDtl.TextMatrix(msfMcDtl.row, 11)
    If Val(msfMcDtl.TextMatrix(msfMcDtl.row, 16)) <> 0 Then lblResponse = msfMcDtl.TextMatrix(msfMcDtl.row, 16)
    If Val(msfMcDtl.TextMatrix(msfMcDtl.row, 17)) <> 0 Then lblResolution = msfMcDtl.TextMatrix(msfMcDtl.row, 17)
    
    txtInstDept = msfMcDtl.TextMatrix(msfMcDtl.row, 6)
    txtInstArea = msfMcDtl.TextMatrix(msfMcDtl.row, 5)
    
End Function

Private Function doClearCntrl()
    txtCustomerName = ""
    txtDept = ""
    txtAreaName = ""
    txtAddress = ""
    cboProdCat(0).ListIndex = -1
    txtMake(0) = ""
    txtProdType(0) = ""
    txtModel(0) = ""
    txtConfig = ""
    txtSerType = ""
    cboStatus.ListIndex = -1
    cboCity.ListIndex = -1
    txtSlaRemarks = ""
End Function

Private Function DoEnableCntrl(blnFlag As Boolean)
    cboProdCat(0).Enabled = blnFlag
    txtMake(0).Enabled = blnFlag
    txtProdType(0).Enabled = blnFlag
    txtModel(0).Enabled = blnFlag
    
    txtConfig.Enabled = blnFlag
    txtProblem.Enabled = blnFlag
    txtDesc.Enabled = blnFlag
    txtEngineer.Enabled = blnFlag
    txtAllottedOn.Enabled = blnFlag
    
    txtRemarks.Enabled = blnFlag
'    txtQty.Enabled = blnFlag
    txtMacNo.Enabled = blnFlag
    cboCity.Enabled = blnFlag
    cboPriority.Enabled = blnFlag
    dtpAllotedTime.Enabled = blnFlag
    
    txtSerType.Enabled = blnFlag
    cboStatus.Enabled = blnFlag
    cboSlaType.Enabled = blnFlag
    
'    chkReopen.Enabled = blnFlag
'    chkCancel.Enabled = blnFlag
    
    txtSlaRemarks.Enabled = blnFlag
    imgHelpMake(0).Enabled = blnFlag
    imgHelpPrdType(0).Enabled = blnFlag
    imgHelpModel(0).Enabled = blnFlag
    imgHelpSerType.Enabled = blnFlag
    
    imgHelpEngineer.Enabled = blnFlag
    imgHelpProblem.Enabled = blnFlag
    
    txtSearch.Enabled = blnFlag
    
End Function

Private Function doEnable(blnFlag As Boolean)
    txtCustomerName.Enabled = blnFlag
    txtDept.Enabled = blnFlag
    txtAreaName.Enabled = blnFlag
    cboProdCat(0).Enabled = blnFlag
    txtMake(0).Enabled = blnFlag
    txtProdType(0).Enabled = blnFlag
    txtModel(0).Enabled = blnFlag
    txtSerType.Enabled = blnFlag
    cboStatus.Enabled = blnFlag
    cboSlaType.Enabled = blnFlag
    txtSlaRemarks.Enabled = blnFlag
    imgHelpMake(0).Enabled = blnFlag
    imgHelpPrdType(0).Enabled = blnFlag
    imgHelpModel(0).Enabled = blnFlag
    imgHelpSerType.Enabled = blnFlag
    
End Function

Private Sub optFilter_Click(Index As Integer)
    If Index = 2 Then
       cmdAction(1).Enabled = False
    Else
       cmdAction(1).Enabled = True
    End If
    Call doLoadListview(Index)
End Sub

Private Sub txtActionTaken_KeyDown(KeyCode As Integer, Shift As Integer)
     Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtAddress_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtAllottedOn_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtAllottedOn_LostFocus()
'Dim dtAllotted As Date
'    If Trim(txtAllottedOn) <> "" Then
'       If IsDate(Trim(txtAllottedOn)) = False Then
'          Call doMsgDisplay("ASSL4004")
'          If txtAllottedOn.Enabled = True Then txtAllottedOn.SetFocus
'          Exit Sub
'       End If
'
'       dtAllotted = txtAllottedOn
'
'       If doDateValidate(dtpCallDate, txtAllottedOn) Then
'          Call doMsgDisplay("ASSL2014", "Allotted Date", "Registration Date")
'          If txtAllottedOn.Enabled = True Then txtAllottedOn.SetFocus
'          Exit Sub
'       End If
'
'       If dtpCallDate = dtAllotted And dtpCallTime > dtpAllotedTime Then
'          Call doMsgDisplay("ASSL2014", "Allotted Time", "Registration Time")
'          If dtpAllotedTime.Enabled = True Then dtpAllotedTime.SetFocus
'       End If
'
'       txtAllottedOn = Format(txtAllottedOn, glblDateFormat)
'    End If
End Sub

Private Sub txtAllottedOn_Validate(Cancel As Boolean)
'    Dim dtAllotted As Date
    If Trim(txtAllottedOn) <> "" Then
       If IsDate(Trim(txtAllottedOn)) = False Then
          Call doMsgDisplay("ASSL4004")
          Cancel = True
          Exit Sub
       End If
       txtAllottedOn = Format(txtAllottedOn, glblDateFormat)
    End If
'
'       dtAllotted = txtAllottedOn
'
'       If doDateValidate(dtpCallDate, txtAllottedOn) Then
'          Call doMsgDisplay("ASSL2014", "Allotted Date", "Registration Date")
'          Cancel = True
'          Exit Sub
'       End If
'
'       If dtpCallDate = dtAllotted And dtpCallTime > dtpAllotedTime Then
'          Call doMsgDisplay("ASSL2014", "Allotted Time", "Registration Time")
'          If dtpAllotedTime.Enabled = True Then dtpAllotedTime.SetFocus
'          Exit Sub
'          'Cancel = True
'       End If
'
'       txtAllottedOn = Format(txtAllottedOn, glblDateFormat)
'    End If
End Sub

Private Sub txtAreaName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtAttDate_KeyDown(KeyCode As Integer, Shift As Integer)
     Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtAttDate_LostFocus()
    If Trim(txtAttDate) <> "" Then
       If IsDate(Trim(txtAttDate)) = False Then
          Call doMsgDisplay("ASSL4004")
          If txtAttDate.Enabled = True Then txtAttDate.SetFocus
          Exit Sub
       End If
    End If
End Sub


Private Sub txtCallNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCallSlipNo_KeyDown(KeyCode As Integer, Shift As Integer)
     Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCancelReason_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCompleted_KeyDown(KeyCode As Integer, Shift As Integer)
     Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCompleted_LostFocus()
    If Trim(txtCompleted) <> "" Then
       If IsDate(Trim(txtCompleted)) = False Then
          Call doMsgDisplay("ASSL4004")
          If txtCompleted.Enabled = True Then txtCompleted.SetFocus
          Exit Sub
       End If
    End If
End Sub

Private Sub txtConfig_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtContactPerson_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustomer_Change(Index As Integer)
'    If Trim(txtCustomer(2)) <> "" And IsDate(txtCustomer(2)) = False Then
'       Call doMsgDisplay("ASSL4004")
'       Exit Sub
'    End If
'    If KeyCode = vbKeyReturn Then
'       Call doSearchRecord(Index)
'       Call doLoadListview(0)
'    End If
'    Call doCtrlKdn(KeyCode, Shift)
    
End Sub

Private Sub txtCustomer_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
''    If Trim(txtCustomer(2)) <> "" And IsDate(txtCustomer(2)) = False Then
''       Call doMsgDisplay("ASSL4004")
''       Exit Sub
''    End If
    If KeyCode = vbKeyReturn Then
       If Trim(txtCustomer(2)) <> "" And IsDate(txtCustomer(2)) = False Then
          Call doMsgDisplay("ASSL4004")
          Exit Sub
       End If
       Call doSearchRecord
       optFilter(0).Value = False
       optFilter(0).Value = True
'       Call doLoadListview(0)
    End If
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustomerName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtDesc_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtEngArea_Change(Index As Integer)
    txtEngName(Index) = ""
    lblAllotEng(Index).Tag = ""
End Sub

Private Sub txtEngArea_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
     Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtEngArea_Validate(Index As Integer, Cancel As Boolean)
    If Trim(txtEngArea(Index)) <> "" Then Call doSelengarea(False, Index)
End Sub

Private Sub txtEngineer_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode <> 13 Then lblEngineer.Tag = ""
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtEngineer_KeyPress(KeyAscii As Integer)
      If KeyAscii <> 13 Then lblEngineer.Tag = ""
End Sub

Private Sub txtEngineer_Validate(Cancel As Boolean)
    If Trim(txtEngineer) <> "" Then Call doselengineer(False)
End Sub

Private Sub txtengname_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
     Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtengname_Validate(Index As Integer, Cancel As Boolean)
    If Trim(txtEngName(Index)) <> "" Then Call doSelAttEngineer(False, Index)
End Sub

Private Sub txtEngRemarks_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtInstArea_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtInstDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtMacNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtMake_Change(Index As Integer)
    txtModel(Index) = ""
End Sub

Private Sub txtMake_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtMake_KeyPress(Index As Integer, KeyAscii As Integer)
    If Index = 1 And cboStandbyDtl.ListIndex = 1 Then KeyAscii = 0
    If Index = 2 And cboReplacegiven.ListIndex = 1 Then KeyAscii = 0
End Sub

Private Sub txtMake_Validate(Index As Integer, Cancel As Boolean)
    If Trim(txtMake(Index)) <> "" Then Call doSelMake(False, Index)
End Sub

Private Sub txtModel_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtModel_KeyPress(Index As Integer, KeyAscii As Integer)
    If Index = 1 And cboStandbyDtl.ListIndex = 1 Then KeyAscii = 0
    If Index = 2 And cboReplacegiven.ListIndex = 1 Then KeyAscii = 0
End Sub

Private Sub txtModel_Validate(Index As Integer, Cancel As Boolean)
    If Trim(txtModel(Index)) <> "" Then Call doSelModel(False, Index)
End Sub

Private Sub txtOrder_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtPendingConfig_KeyDown(KeyCode As Integer, Shift As Integer)
     Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtPhone_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtProblem_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtProblem_Validate(Cancel As Boolean)
    If Trim(txtProblem) <> "" Then Call doSelProblem(False)
    txtDesc = strSelName
End Sub

Private Sub txtProdType_Change(Index As Integer)
    txtModel(Index) = ""
End Sub

Private Sub txtProdType_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtProdType_KeyPress(Index As Integer, KeyAscii As Integer)
    If Index = 1 And cboStandbyDtl.ListIndex = 1 Then KeyAscii = 0
    If Index = 2 And cboReplacegiven.ListIndex = 1 Then KeyAscii = 0
End Sub

Private Sub txtProdType_Validate(Index As Integer, Cancel As Boolean)
    If Trim(txtProdType(Index)) <> "" Then Call doSelType(False, Index)
End Sub

Private Sub txtQty_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtRemarks_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtReplaceConfig_KeyDown(KeyCode As Integer, Shift As Integer)
     Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtReplaceConfig_KeyPress(KeyAscii As Integer)
    If cboReplacegiven.ListIndex = 1 Then KeyAscii = 0
End Sub

Private Sub txtsearch_Change()
    Call doSelCustomer
End Sub

Private Sub txtsearch_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSearchArea_Change()
    Call doLoadMacDtls
End Sub

Private Sub txtSerType_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtSerType_Validate(Cancel As Boolean)
    If Trim(txtSerType) <> "" Then Call doSelSerType(False)
End Sub

Private Sub txtSlaRemarks_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtStandByConfig_KeyDown(KeyCode As Integer, Shift As Integer)
     Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtStandByConfig_KeyPress(KeyAscii As Integer)
    If cboStandbyDtl.ListIndex = 1 Then KeyAscii = 0
End Sub

Public Sub doLockme()
    Call doLockControl
    ReDim strArrCtrl(UBound(arrCtrls))
    strArrCtrl = arrCtrls
    Erase arrCtrls
End Sub

Private Function doLockControl()

Dim ctlFrm As Control

For Each ctlFrm In fraMain
    ctlFrm.Enabled = False
Next
End Function

Private Sub doUnlockme()
    arrCtrls = strArrCtrl
    Call doUnlockControls
    Erase strArrCtrl
End Sub

Private Function doUnlockControls()

If UBound(arrCtrls) = 0 Then Exit Function

Dim frmCtrlCnt As Integer
Dim ctlFrm As Control
Dim strCtrl As String
Dim jLoop As Integer
frmCtrlCnt = UBound(arrCtrls)

For Each ctlFrm In fraMain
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

