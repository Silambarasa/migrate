VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmconver 
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   7305
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   11715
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
   ScaleHeight     =   7305
   ScaleWidth      =   11715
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
      TabIndex        =   7
      Top             =   0
      Width           =   12255
      Begin VB.CommandButton cmdOk 
         Caption         =   "Ok"
         Height          =   300
         Left            =   9480
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   6720
         Width           =   1000
      End
      Begin VB.CommandButton cmdCancel 
         Appearance      =   0  'Flat
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   300
         Left            =   10560
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   6720
         Width           =   1000
      End
      Begin TabDlg.SSTab SSTab1 
         Height          =   6135
         Left            =   240
         TabIndex        =   12
         Top             =   480
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   10821
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         TabCaption(0)   =   "Customer Details"
         TabPicture(0)   =   "frmconver.frx":0000
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "imgHelpManage"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "lblCaptionCustomer(15)"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "lblCaptionCustomer(0)"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "lblCaptionCustomer(1)"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "Label6"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "Shape2"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "Shape4"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "lblCaptionCustomer(2)"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "imgHelpCancel"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "Label2"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "Label3"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "lstCustomer"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "txtcustsearch"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).Control(13)=   "txtCustomerName"
         Tab(0).Control(13).Enabled=   0   'False
         Tab(0).Control(14)=   "txtdept"
         Tab(0).Control(14).Enabled=   0   'False
         Tab(0).Control(15)=   "txtarea"
         Tab(0).Control(15).Enabled=   0   'False
         Tab(0).Control(16)=   "optWarranty"
         Tab(0).Control(16).Enabled=   0   'False
         Tab(0).Control(17)=   "optService"
         Tab(0).Control(17).Enabled=   0   'False
         Tab(0).Control(18)=   "txtCancel"
         Tab(0).Control(18).Enabled=   0   'False
         Tab(0).Control(19)=   "txtoeno"
         Tab(0).Control(19).Enabled=   0   'False
         Tab(0).ControlCount=   20
         TabCaption(1)   =   "Machine Details"
         TabPicture(1)   =   "frmconver.frx":001C
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Shape3"
         Tab(1).Control(1)=   "fraEntryDtl"
         Tab(1).ControlCount=   2
         Begin VB.TextBox txtoeno 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1800
            MaxLength       =   50
            TabIndex        =   29
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   1200
            Width           =   1800
         End
         Begin VB.TextBox txtCancel 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1800
            TabIndex        =   26
            Top             =   2520
            Visible         =   0   'False
            Width           =   4815
         End
         Begin VB.OptionButton optService 
            Caption         =   "Service"
            Height          =   195
            Left            =   3240
            TabIndex        =   1
            Top             =   540
            Visible         =   0   'False
            Width           =   1095
         End
         Begin VB.OptionButton optWarranty 
            Caption         =   "Warranty"
            Height          =   195
            Left            =   1920
            TabIndex        =   0
            Top             =   540
            Value           =   -1  'True
            Visible         =   0   'False
            Width           =   1215
         End
         Begin VB.Frame fraEntryDtl 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   5415
            Left            =   -74760
            TabIndex        =   13
            Top             =   480
            Width           =   10815
            Begin VB.OptionButton opt_can 
               Caption         =   "Cancel Reason"
               Height          =   375
               Left            =   2400
               TabIndex        =   54
               Top             =   720
               Width           =   975
            End
            Begin VB.TextBox txt_mcno 
               Height          =   285
               Left            =   600
               TabIndex        =   49
               Top             =   720
               Width           =   1575
            End
            Begin VB.OptionButton opt_ot1 
               Caption         =   "One Time"
               Height          =   195
               Left            =   9000
               TabIndex        =   48
               Top             =   360
               Width           =   1215
            End
            Begin VB.CommandButton cmdok1 
               Caption         =   "Ok"
               Height          =   315
               Left            =   9960
               Style           =   1  'Graphical
               TabIndex        =   41
               Top             =   840
               Width           =   645
            End
            Begin VB.OptionButton opt_upr1 
               Caption         =   "Underprocessing"
               Height          =   255
               Left            =   5040
               TabIndex        =   40
               Top             =   360
               Width           =   1815
            End
            Begin VB.OptionButton opt_con1 
               Caption         =   "Converted"
               Height          =   255
               Left            =   3600
               TabIndex        =   39
               Top             =   360
               Width           =   1815
            End
            Begin VB.OptionButton opt_war1 
               Caption         =   "Warranty"
               Height          =   255
               Left            =   2400
               TabIndex        =   38
               Top             =   360
               Width           =   1815
            End
            Begin VB.OptionButton opt_cre1 
               Caption         =   "Customer Rejected"
               Height          =   255
               Left            =   6960
               TabIndex        =   37
               Top             =   360
               Width           =   2055
            End
            Begin VB.Frame formopt 
               Height          =   3855
               Left            =   2160
               TabIndex        =   30
               Top             =   1440
               Visible         =   0   'False
               Width           =   8535
               Begin VB.TextBox txt_cancelremarks 
                  Height          =   765
                  Left            =   4800
                  TabIndex        =   55
                  Top             =   2760
                  Visible         =   0   'False
                  Width           =   3180
               End
               Begin VB.OptionButton Option2 
                  Caption         =   "Cancel Reason"
                  Height          =   375
                  Left            =   720
                  TabIndex        =   53
                  Top             =   2760
                  Width           =   975
               End
               Begin VB.ComboBox reas1 
                  Height          =   315
                  Left            =   1680
                  Style           =   2  'Dropdown List
                  TabIndex        =   52
                  Top             =   2760
                  Width           =   2895
               End
               Begin VB.OptionButton opt_ot 
                  Caption         =   "One Time"
                  Height          =   495
                  Left            =   720
                  TabIndex        =   47
                  Top             =   2280
                  Width           =   1815
               End
               Begin VB.TextBox txtamcoeno 
                  Height          =   405
                  Left            =   2160
                  TabIndex        =   43
                  Top             =   960
                  Visible         =   0   'False
                  Width           =   4455
               End
               Begin VB.CommandButton cmdoptcancel 
                  Appearance      =   0  'Flat
                  Caption         =   "Cancel"
                  CausesValidation=   0   'False
                  Height          =   300
                  Left            =   1800
                  Style           =   1  'Graphical
                  TabIndex        =   36
                  Top             =   3240
                  Width           =   1000
               End
               Begin VB.CommandButton cmdoptok 
                  Caption         =   "Ok"
                  Height          =   300
                  Left            =   720
                  Style           =   1  'Graphical
                  TabIndex        =   35
                  Top             =   3240
                  Width           =   1000
               End
               Begin VB.OptionButton opt_cre 
                  Caption         =   "Customer Rejected"
                  Height          =   375
                  Left            =   720
                  TabIndex        =   34
                  Top             =   1920
                  Width           =   2535
               End
               Begin VB.OptionButton opt_war 
                  Caption         =   "Warranty"
                  Height          =   375
                  Left            =   720
                  TabIndex        =   33
                  Top             =   480
                  Width           =   1815
               End
               Begin VB.OptionButton opt_con 
                  Caption         =   "Converted"
                  Height          =   375
                  Left            =   720
                  TabIndex        =   32
                  Top             =   960
                  Width           =   1815
               End
               Begin VB.OptionButton opt_upr 
                  Caption         =   "Underprocessing"
                  Height          =   375
                  Left            =   720
                  TabIndex        =   31
                  Top             =   1440
                  Width           =   1815
               End
               Begin VB.Label Label8 
                  Caption         =   "Cancel Remarks"
                  Height          =   255
                  Left            =   4920
                  TabIndex        =   56
                  Top             =   2400
                  Visible         =   0   'False
                  Width           =   1695
               End
               Begin VB.Label Label4 
                  Caption         =   "AMC OE No"
                  Height          =   255
                  Left            =   2880
                  TabIndex        =   44
                  Top             =   720
                  Visible         =   0   'False
                  Width           =   1695
               End
            End
            Begin MSComctlLib.ListView lstactive 
               Height          =   3855
               Left            =   120
               TabIndex        =   24
               Top             =   1560
               Width           =   10575
               _ExtentX        =   18653
               _ExtentY        =   6800
               View            =   3
               LabelWrap       =   -1  'True
               HideSelection   =   -1  'True
               FullRowSelect   =   -1  'True
               GridLines       =   -1  'True
               _Version        =   393217
               ForeColor       =   -2147483640
               BackColor       =   -2147483643
               BorderStyle     =   1
               Appearance      =   0
               NumItems        =   18
               BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  Text            =   "Status"
                  Object.Width           =   2822
               EndProperty
               BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   1
                  Text            =   "Inst No"
                  Object.Width           =   3175
               EndProperty
               BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   2
                  Text            =   "Recordid"
                  Object.Width           =   0
               EndProperty
               BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   3
                  Text            =   "Machine Number"
                  Object.Width           =   0
               EndProperty
               BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   4
                  Text            =   "Machine Number"
                  Object.Width           =   3528
               EndProperty
               BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   5
                  Text            =   "Created Date"
                  Object.Width           =   2540
               EndProperty
               BeginProperty ColumnHeader(7) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   6
                  Text            =   "Make"
                  Object.Width           =   1764
               EndProperty
               BeginProperty ColumnHeader(8) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   7
                  Text            =   "Model"
                  Object.Width           =   2646
               EndProperty
               BeginProperty ColumnHeader(9) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   8
                  Text            =   "Config"
                  Object.Width           =   3528
               EndProperty
               BeginProperty ColumnHeader(10) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   9
                  Text            =   "Originating Area"
                  Object.Width           =   3175
               EndProperty
               BeginProperty ColumnHeader(11) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   10
                  Text            =   "Supporting Area"
                  Object.Width           =   3175
               EndProperty
               BeginProperty ColumnHeader(12) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   11
                  Text            =   "Customer Address"
                  Object.Width           =   0
               EndProperty
               BeginProperty ColumnHeader(13) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   12
                  Text            =   "Inst. Area"
                  Object.Width           =   3175
               EndProperty
               BeginProperty ColumnHeader(14) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   13
                  Text            =   "Inst. Dept"
                  Object.Width           =   0
               EndProperty
               BeginProperty ColumnHeader(15) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   14
                  Text            =   "Warranty St. Date"
                  Object.Width           =   2469
               EndProperty
               BeginProperty ColumnHeader(16) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   15
                  Text            =   "Warranty E. Date"
                  Object.Width           =   2469
               EndProperty
               BeginProperty ColumnHeader(17) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   16
                  Text            =   "AMC OE No"
                  Object.Width           =   2540
               EndProperty
               BeginProperty ColumnHeader(18) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   17
                  Text            =   "Cancel Remarks"
                  Object.Width           =   2540
               EndProperty
            End
            Begin VB.Frame Frame1 
               Caption         =   "To Update all machines"
               Height          =   1455
               Left            =   2160
               TabIndex        =   42
               Top             =   0
               Width           =   8535
               Begin VB.TextBox txt_cancelremarks1 
                  Height          =   405
                  Left            =   5400
                  TabIndex        =   57
                  Top             =   720
                  Visible         =   0   'False
                  Width           =   2340
               End
               Begin VB.ComboBox reas 
                  Height          =   315
                  Left            =   1320
                  Style           =   2  'Dropdown List
                  TabIndex        =   51
                  Top             =   720
                  Width           =   2535
               End
               Begin VB.TextBox txtamcoenoup 
                  Height          =   405
                  Left            =   5400
                  TabIndex        =   45
                  Top             =   720
                  Visible         =   0   'False
                  Width           =   2415
               End
               Begin VB.Label Label9 
                  Caption         =   "Cancel Remarks"
                  Height          =   255
                  Left            =   3960
                  TabIndex        =   58
                  Top             =   840
                  Visible         =   0   'False
                  Width           =   1695
               End
               Begin VB.Label Label5 
                  Caption         =   "AMC OE No"
                  Height          =   255
                  Left            =   4440
                  TabIndex        =   46
                  Top             =   840
                  Visible         =   0   'False
                  Width           =   1695
               End
            End
            Begin MSComCtl2.DTPicker dtpAsDt 
               Height          =   255
               Left            =   3720
               TabIndex        =   8
               Top             =   120
               Visible         =   0   'False
               Width           =   1335
               _ExtentX        =   2355
               _ExtentY        =   450
               _Version        =   393216
               Format          =   74055681
               CurrentDate     =   37602
            End
            Begin VB.CommandButton cmdPassive 
               Caption         =   "Ok"
               Height          =   300
               Left            =   2400
               Style           =   1  'Graphical
               TabIndex        =   9
               Top             =   97
               Visible         =   0   'False
               Width           =   1000
            End
            Begin VB.CheckBox ChkAll 
               Caption         =   "All"
               Height          =   255
               Left            =   7200
               TabIndex        =   25
               Top             =   0
               Visible         =   0   'False
               Width           =   1095
            End
            Begin VB.Label Label7 
               Caption         =   "Sr. No"
               Height          =   255
               Left            =   0
               TabIndex        =   50
               Top             =   840
               Width           =   735
            End
            Begin VB.Label Label1 
               Caption         =   "As On"
               Height          =   255
               Left            =   3000
               TabIndex        =   23
               Top             =   120
               Visible         =   0   'False
               Width           =   615
            End
            Begin VB.Shape Shape5 
               BorderColor     =   &H00008000&
               BorderWidth     =   2
               Height          =   465
               Left            =   0
               Top             =   -480
               Width           =   10815
            End
            Begin VB.Shape Shape9 
               BorderColor     =   &H00008000&
               BorderWidth     =   2
               Height          =   4425
               Left            =   1080
               Top             =   240
               Visible         =   0   'False
               Width           =   10815
            End
         End
         Begin VB.TextBox txtarea 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1800
            MaxLength       =   50
            TabIndex        =   4
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   2115
            Width           =   4080
         End
         Begin VB.TextBox txtdept 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1800
            MaxLength       =   50
            TabIndex        =   3
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   1800
            Width           =   4080
         End
         Begin VB.TextBox txtCustomerName 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1800
            MaxLength       =   50
            TabIndex        =   2
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   1500
            Width           =   3840
         End
         Begin VB.TextBox txtcustsearch 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   7200
            MaxLength       =   50
            TabIndex        =   5
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   480
            Visible         =   0   'False
            Width           =   3840
         End
         Begin MSComctlLib.ListView lstCustomer 
            Height          =   5055
            Left            =   7320
            TabIndex        =   6
            Top             =   840
            Visible         =   0   'False
            Width           =   3615
            _ExtentX        =   6376
            _ExtentY        =   8916
            View            =   3
            LabelWrap       =   -1  'True
            HideSelection   =   -1  'True
            FullRowSelect   =   -1  'True
            GridLines       =   -1  'True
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
               Text            =   "Area"
               Object.Width           =   2646
            EndProperty
            BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   2
               Text            =   "Branch/Dept"
               Object.Width           =   2646
            EndProperty
            BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   3
               Text            =   "Custcode"
               Object.Width           =   0
            EndProperty
            BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   4
               Text            =   "areacode"
               Object.Width           =   0
            EndProperty
            BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   5
               Text            =   "Deptcode"
               Object.Width           =   0
            EndProperty
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "OE No"
            Height          =   195
            Left            =   240
            TabIndex        =   28
            Top             =   1200
            Width           =   525
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Cancel Reason"
            Height          =   195
            Left            =   240
            TabIndex        =   27
            Top             =   2520
            Visible         =   0   'False
            Width           =   1515
         End
         Begin VB.Image imgHelpCancel 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   6600
            Stretch         =   -1  'True
            Top             =   2520
            Visible         =   0   'False
            Width           =   255
         End
         Begin VB.Label lblCaptionCustomer 
            AutoSize        =   -1  'True
            Caption         =   "Type"
            ForeColor       =   &H80000007&
            Height          =   195
            Index           =   2
            Left            =   240
            TabIndex        =   22
            Top             =   540
            Visible         =   0   'False
            Width           =   420
         End
         Begin VB.Shape Shape4 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   345
            Left            =   1800
            Top             =   480
            Visible         =   0   'False
            Width           =   3015
         End
         Begin VB.Shape Shape2 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   5625
            Left            =   120
            Top             =   360
            Width           =   11055
         End
         Begin VB.Shape Shape3 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   5625
            Left            =   -74880
            Top             =   360
            Width           =   11055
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
            Left            =   6105
            TabIndex        =   17
            Top             =   525
            Visible         =   0   'False
            Width           =   945
         End
         Begin VB.Label lblCaptionCustomer 
            AutoSize        =   -1  'True
            Caption         =   "Area Name"
            ForeColor       =   &H80000007&
            Height          =   195
            Index           =   1
            Left            =   240
            TabIndex        =   16
            Top             =   2160
            Width           =   960
         End
         Begin VB.Label lblCaptionCustomer 
            AutoSize        =   -1  'True
            Caption         =   "Dept. / Branch"
            ForeColor       =   &H80000007&
            Height          =   195
            Index           =   0
            Left            =   240
            TabIndex        =   15
            Top             =   1860
            Width           =   1260
         End
         Begin VB.Label lblCaptionCustomer 
            AutoSize        =   -1  'True
            Caption         =   "Customer Name"
            ForeColor       =   &H80000007&
            Height          =   195
            Index           =   15
            Left            =   240
            TabIndex        =   14
            Top             =   1530
            Width           =   1395
         End
         Begin VB.Image imgHelpManage 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   5625
            Stretch         =   -1  'True
            Top             =   900
            Visible         =   0   'False
            Width           =   255
         End
      End
      Begin VB.Shape Shape1 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   7005
         Left            =   120
         Top             =   120
         Width           =   11535
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   9
         Left            =   360
         TabIndex        =   21
         Top             =   6720
         Width           =   105
      End
      Begin VB.Label lblCustomer 
         AutoSize        =   -1  'True
         Caption         =   "Enquiry ID"
         Height          =   195
         Index           =   0
         Left            =   2880
         TabIndex        =   20
         Top             =   -3210
         Width           =   915
      End
      Begin VB.Label lblReq 
         AutoSize        =   -1  'True
         Caption         =   "Required"
         Height          =   195
         Index           =   0
         Left            =   480
         TabIndex        =   19
         Top             =   6720
         Width           =   765
      End
      Begin VB.Label lblCust 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000004&
         Caption         =   "Post Expiery Updation"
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
         Left            =   4530
         TabIndex        =   18
         Top             =   180
         Width           =   2535
      End
   End
End
Attribute VB_Name = "frmconver"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'Date Started :14/12/2002
'Programmer:V.Bhuvaneshwaran
'select * from tbl_custname
Sub doclearform()
txtCustomerName.Tag = ""
txtCustomerName.Text = ""
txtarea.Text = ""
txtarea.Tag = ""
txtdept.Tag = ""
txtdept.Text = ""
txtcustsearch.Text = ""
lstCustomer.ListItems.Clear
lstactive.ListItems.Clear
End Sub
Private Function doSelcancelreason(blnFlag As Boolean)
Dim strsql As String
    strsql = " Select T_cancel_desc,T_cancel_reason_code FROM Tbl_Cancel_Reason_Master Order By T_cancel_desc "
    Call frmLstVew.dolvwcommonadd(strsql, "Cancelation Reasons List", Replace(Trim(txtCancel), "'", "''"), blnFlag)
    txtCancel = strSelName
    txtCancel.Tag = strSelCode
End Function
Private Sub add_reas()
Dim strsql As String
Dim adds As New ADODB.Recordset
    strsql = " Select T_cancel_desc,T_cancel_reason_code FROM Tbl_Cancel_Reason_Master Order By T_cancel_desc "
    Call doSqlSelect(strsql, adds)
    
    reas.Clear
    reas1.Clear
    Do While Not adds.EOF = True
    reas.AddItem (adds(0))
    reas1.AddItem (adds(0))
    adds.MoveNext
    Loop
adds.Close
End Sub
Private Sub reason(s As String)
Dim strsql As String
Dim adds As New ADODB.Recordset
    strsql = " Select T_cancel_desc,T_cancel_reason_code FROM Tbl_Cancel_Reason_Master where T_cancel_desc='" & s & "' Order By T_cancel_desc "
    Call doSqlSelect(strsql, adds)
    
Dim ss As String
ss = ""
Do While Not adds.EOF = True
ss = adds(0)
adds.MoveNext
Loop
If Trim(ss) = "" Then
Else
reas1.Text = ss
End If
adds.Close
End Sub
Private Function doSelCustomer(strpass As String)
Dim strsql As String
Dim adrscustlist As New ADODB.Recordset
Dim itmlist As ListItem
lstCustomer.ListItems.Clear
If optWarranty.Value = True Then
   strsql = "SELECT DISTINCT a.t_custcode as custcode,c.t_custname as custname, a.t_areacode as areacode,d.T_AreaName as areaname, a.t_deptcode as deptcode,e.t_deptname as deptname FROM tbl_installation AS a,tbl_installation_oldconfiguration b,tbl_custname AS c," _
        & " tbl_custarea AS d, tbl_custdept AS e WHERE a.n_recordid=b.n_recordid and a.T_CustCode=c.T_custcode and a.t_areacode=d.t_areacode " _
        & " and a.t_deptcode=e.t_deptcode and b.t_conflag='N'" + strpass
ElseIf optService.Value = True Then
   strsql = "SELECT DISTINCT a.t_custcode as custcode,c.t_custname as custname, a.t_areacode as areacode,d.T_AreaName as areaname, a.t_deptcode as deptcode,e.t_deptname as deptname FROM tbl_amc_header AS a,tbl_amc_detail b,tbl_custname AS c," _
        & " tbl_custarea AS d, tbl_custdept AS e WHERE a.n_recordid=b.n_recordid and a.T_CustCode=c.T_custcode and a.t_areacode=d.t_areacode " _
        & " and a.t_deptcode=e.t_deptcode and  b.t_conflag='N'" + strpass
End If
Call doSqlSelect(strsql, adrscustlist)
If adrscustlist.RecordCount > 0 Then
    adrscustlist.MoveFirst
    Do While Not adrscustlist.EOF
        Set itmlist = lstCustomer.ListItems.Add(, , adrscustlist!CustName)
        If Not IsNull(adrscustlist!AreaName) Then
            itmlist.SubItems(1) = adrscustlist!AreaName
        End If
        If Not IsNull(adrscustlist!DeptName) Then
            itmlist.SubItems(2) = adrscustlist!DeptName
        End If
        If Not IsNull(adrscustlist!custcode) Then
            itmlist.SubItems(3) = adrscustlist!custcode
        End If
        If Not IsNull(adrscustlist!areacode) Then
            itmlist.SubItems(4) = adrscustlist!areacode
        End If
        If Not IsNull(adrscustlist!deptcode) Then
            itmlist.SubItems(5) = adrscustlist!deptcode
        End If
        adrscustlist.MoveNext
     Loop
End If
End Function

Private Sub doGridSet()
'Dim iLoop As Integer
''With msfDisplayDtl

If optWarranty.Value = True Then
   lstactive.ColumnHeaders.Item(2) = "Inst.No"
   'lstactive.ColumnHeaders.Item(5) = "Created Date"
   lstactive.ColumnHeaders.Item(15) = "Warranty St. Date"
   lstactive.ColumnHeaders.Item(16) = "Warranty End Date"

ElseIf optService.Value = True Then
   lstactive.ColumnHeaders.Item(2) = "Cont.No"
   lstactive.ColumnHeaders.Item(5) = "Cont.Date"
   lstactive.ColumnHeaders.Item(14) = "AMC St. Date"
   lstactive.ColumnHeaders.Item(15) = "AMC End Date"
End If
End Sub

Private Sub chkCancel_Click()
If chkCancel.Visible = True And chkCancel.Value = 1 Then
   msfEntryDtl.TextMatrix(msfEntryDtl.row, 0) = "Y"
Else
   msfEntryDtl.TextMatrix(msfEntryDtl.row, 0) = ""
End If
End Sub

Private Sub ChkAll_Click()
Dim introw As Integer
If ChkAll.Value = 1 Then
   
   For introw = 1 To lstactive.ListItems.count
        lstactive.ListItems(introw).Checked = True
   Next introw
Else
   For introw = 1 To lstactive.ListItems.count
        lstactive.ListItems(introw).Checked = False
   Next introw
End If
End Sub

Private Sub cmdCancel_Click()
Unload Me
End Sub

Private Sub cmdok_Click()
Dim strsql As String
Dim introw As Double

Dim strtemp As String
If Len(Trim(txtoeno)) = 0 Then
  MsgBox "Please Enter HO OE Number"
  txtoeno.SetFocus
  Exit Sub
End If
'If Len(Trim(txtCancel)) = 0 Then
'  MsgBox "Please Select Cancellation Reason"
'  txtCancel.SetFocus
'  Exit Sub
'End If



If lstactive.ListItems.count > 0 Then
'If Len(Trim(txtCancel)) > 0 Then
'   strtemp = "N"
  For introw = 1 To lstactive.ListItems.count
  
  If Trim(lstactive.ListItems(introw).Text) = "WAR" Then
   strsql = "update tbl_installation_oldconfiguration set t_conver ='" & lstactive.ListItems(introw).Text & "', t_amcoe = '" & lstactive.ListItems(introw).SubItems(16) & "' where n_recordid = " & lstactive.ListItems(introw).SubItems(2) & " and n_icconfigno = " & lstactive.ListItems(introw).SubItems(3) & ""
         Call doSqlUpdate(strsql)
ElseIf Trim(lstactive.ListItems(introw).Text) = "CON" Then
 strsql = "update tbl_installation_oldconfiguration set t_conver ='" & lstactive.ListItems(introw).Text & "', t_amcoe = '" & lstactive.ListItems(introw).SubItems(16) & "' where n_recordid = " & lstactive.ListItems(introw).SubItems(2) & " and n_icconfigno = " & lstactive.ListItems(introw).SubItems(3) & ""
         Call doSqlUpdate(strsql)
ElseIf Trim(lstactive.ListItems(introw).Text) = "UPR" Then
 strsql = "update tbl_installation_oldconfiguration set t_conver ='" & lstactive.ListItems(introw).Text & "', t_amcoe = '" & lstactive.ListItems(introw).SubItems(16) & "' where n_recordid = " & lstactive.ListItems(introw).SubItems(2) & " and n_icconfigno = " & lstactive.ListItems(introw).SubItems(3) & ""
         Call doSqlUpdate(strsql)
ElseIf Trim(lstactive.ListItems(introw).Text) = "CRE" Then
 strsql = "update tbl_installation_oldconfiguration set t_conver ='" & lstactive.ListItems(introw).Text & "', t_amcoe = '" & lstactive.ListItems(introw).SubItems(16) & "' where n_recordid = " & lstactive.ListItems(introw).SubItems(2) & " and n_icconfigno = " & lstactive.ListItems(introw).SubItems(3) & ""
         Call doSqlUpdate(strsql)
ElseIf Trim(lstactive.ListItems(introw).Text) = "OT" Then
 strsql = "update tbl_installation_oldconfiguration set t_conver ='" & lstactive.ListItems(introw).Text & "', t_amcoe = '" & lstactive.ListItems(introw).SubItems(16) & "' where n_recordid = " & lstactive.ListItems(introw).SubItems(2) & " and n_icconfigno = " & lstactive.ListItems(introw).SubItems(3) & ""
         Call doSqlUpdate(strsql)
Else

Dim strsql5 As String
Dim adds As New ADODB.Recordset
    strsql5 = " Select T_cancel_desc,T_cancel_reason_code FROM Tbl_Cancel_Reason_Master where T_cancel_desc='" & Trim(lstactive.ListItems(introw).Text) & "' Order By T_cancel_desc "
    Call doSqlSelect(strsql5, adds)
    
Dim ss As String
Dim code As String
ss = ""
code = ""
Do While Not adds.EOF = True
ss = adds(0)
code = adds(1)
adds.MoveNext
Loop
adds.Close
strsql = "update tbl_installation_oldconfiguration set t_conflag = 'CAN',t_conver ='" & code & "', t_cancelrem = '" & lstactive.ListItems(introw).SubItems(17) & "' where n_recordid = " & lstactive.ListItems(introw).SubItems(2) & " and n_icconfigno = " & lstactive.ListItems(introw).SubItems(3) & ""
         Call doSqlUpdate(strsql)
End If



   Next introw
   
   strsql = "update tbl_installation set D_updateddate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " where T_OENO = '" & Trim(txtoeno) & "'"
         Call doSqlUpdate(strsql)
         Call doMsgDisplay("ASSL2015", "Updated")
         txtoeno = ""
         txtCustomerName = ""
         txtCancel = ""
         txtdept = ""
         txtarea = ""
         txtoeno.SetFocus
          'select * from tbl_callheader
           'SSTAmc.TabEnabled(2) = False
           SSTab1.TabVisible(1) = True
'   If strtemp = "N" Then
'      Call doMsgDisplay("ASSL9999", "Select the Record to be converted")
'      Exit Sub
'   Else
'         Call doclearform
'         lstactive.ListItems.Clear
'         SSTab1.Tab = 0
'         Call doMsgDisplay("ASSL2015", "Updated")
'   End If
'   Else
'       Call doMsgDisplay("ASSL2025", "Cancelation Reason")
'       Exit Sub
'   End If
'Else
'      Call doMsgDisplay("ASSL2007")
'      Exit Sub
End If
End Sub

Private Sub cmdoptcancel_Click()
txt_cancelremarks = ""
formopt.Visible = False
End Sub

Private Sub cmdoptok_Click()
'MsgBox lstactive.ListItems(1).ListSubItems.count
If opt_war = True Then
lstactive.SelectedItem.Text = "WAR"
ElseIf opt_con = True Then
lstactive.SelectedItem.Text = "CON"
lstactive.SelectedItem.SubItems(16) = txtamcoeno.Text
ElseIf opt_upr = True Then
lstactive.SelectedItem.Text = "UPR"
ElseIf opt_cre = True Then
lstactive.SelectedItem.Text = "CRE"
ElseIf opt_ot = True Then
lstactive.SelectedItem.Text = "OT"
ElseIf Option2 = True Then
lstactive.SelectedItem.Text = reas1.Text
lstactive.SelectedItem.SubItems(17) = txt_cancelremarks
End If
txt_cancelremarks = ""
formopt.Visible = False
End Sub

Private Sub cmdPassive_Click()
Dim strsql As String
Dim introw As Integer
Dim itmlist As ListItem
Dim adrstocancel As New ADODB.Recordset
If Len(Trim(txtCustomerName)) > 0 Then
If optWarranty.Value = True Then
   strsql = "SELECT b.T_MachineNumber,a.T_ICNo, a.N_recordid, b.N_ICConfigNo, a.D_InstallDate, f.t_vendorname, f.T_machinemodelname, b.T_ConfigDetails, b.T_OriginatingAName, b.t_SupportingANAme, b.T_Address, d.t_areaname, b.D_WarrantyStDate, b.D_WarrantyEndDate " _
        & " FROM tbl_installation AS a, TBL_installation_oldconfiguration AS B, tbl_custname AS C, tbl_custarea AS D, Tbl_machine_model AS f" _
        & " WHERE A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And b.t_areacode=d.t_areacode And f.n_recordid=b.T_machinemodel And b.t_conflag='N' and b.d_warrantyenddate <= " & glblDateConnect & Format(dtpAsDt, glblDateFormat) & glblDateConnect & " and" _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "' and a.t_areacode='" & Trim(txtarea.Tag) & "' and a.t_deptcode='" & Trim(txtdept.Tag) & "'" _
        & " Union all SELECT b.T_MachineNumber,a.T_ICNo, a.N_recordid, b.N_ICConfigNo, a.D_InstallDate, e.t_vendorname, e.T_machinemodelname, b.T_ConfigDetails, b.T_OriginatingAName, b.t_SupportingANAme, b.T_Address, d.t_areaname,b.D_WarrantyStDate, b.D_WarrantyEndDate " _
        & " FROM tbl_installation AS a, TBL_installation_oldconfiguration AS B, tbl_custname AS C, tbl_custarea AS D, Tbl_machine_model AS e" _
        & " WHERE A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And (b.t_areacode is null or b.t_areacode='') And e.n_recordid=b.T_machinemodel And b.t_conflag='N' and b.d_warrantyenddate <= " & glblDateConnect & Format(dtpAsDt, glblDateFormat) & glblDateConnect & " and " _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "' and a.t_areacode='" & Trim(txtarea.Tag) & "' and a.t_deptcode='" & Trim(txtdept.Tag) & "'" _
        
ElseIf optService.Value = True Then
   strsql = "SELECT a.T_AMCContractNumber, a.N_recordid, b.N_AmcConfigSNo, a.D_AMCContractDate, f.t_vendorname, f.T_machinemodelname, b.T_Configuration, b.T_OriginatingAName, b.t_SupportingANAme, b.T_custaddr, d.t_areaname,  a.D_AMCStartDate, a.D_AMCExpiryDate " _
        & " FROM tbl_amc_header AS a, TBL_amc_detail AS B, tbl_custname AS C, tbl_custarea AS D, Tbl_machine_model AS f" _
        & " WHERE A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And b.t_areacode=d.t_areacode And f.n_recordid=b.T_machinemodel And b.t_conflag='N' and a.d_amcexpirydate<=" & glblDateConnect & Format(dtpAsDt, glblDateFormat) & glblDateConnect & " and" _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "' and a.t_areacode='" & Trim(txtarea.Tag) & "' and a.t_deptcode='" & Trim(txtdept.Tag) & "'" _
        & " Union all SELECT a.T_AMCContractNumber, a.N_recordid, b.N_AmcConfigSNo, a.D_AMCContractDate, '','', b.T_Configuration, b.T_OriginatingAName, b.t_SupportingANAme, b.T_custaddr, d.t_areaname,a.D_AMCStartDate, a.D_AMCExpiryDate " _
        & " FROM tbl_amc_header AS a, TBL_amc_detail AS B, tbl_custname AS C, tbl_custarea AS D" _
        & " WHERE A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And b.t_areacode=d.t_areacode And (b.T_machinemodel is null or b.T_machinemodel='') And b.t_conflag='N' and a.D_AMCExpiryDate<=" & glblDateConnect & Format(dtpAsDt, glblDateFormat) & glblDateConnect & " and " _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "' and a.t_areacode='" & Trim(txtarea.Tag) & "' and a.t_deptcode='" & Trim(txtdept.Tag) & "'" _
        & " Union all SELECT a.T_AMCContractNumber, a.N_recordid, b.N_AmcConfigSNo, a.D_AMCContractDate, e.t_vendorname, e.T_machinemodelname, b.T_Configuration, b.T_OriginatingAName, b.t_SupportingANAme, b.T_custaddr, '',  a.D_AMCStartDate, a.D_AMCExpiryDate " _
        & " FROM tbl_amc_header AS a, TBL_amc_detail AS B, tbl_custname AS C, Tbl_machine_model AS e" _
        & " WHERE A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And (b.t_areacode is null or b.t_areacode='') And e.n_recordid=b.T_machinemodel And b.t_conflag='N' and a.D_AMCexpiryDate<=" & glblDateConnect & Format(dtpAsDt, glblDateFormat) & glblDateConnect & " and " _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "' and a.t_areacode='" & Trim(txtarea.Tag) & "' and a.t_deptcode='" & Trim(txtdept.Tag) & "'" _
        & " Union all SELECT a.T_AMCContractNumber, a.N_recordid, b.N_AmcConfigSNo, a.D_AMCContractDate, '','', b.T_Configuration, b.T_OriginatingAName, b.t_SupportingANAme, b.T_custaddr, '', a.D_AMCStartDate, a.D_AMCExpiryDate " _
        & " FROM tbl_amc_header AS a, TBL_amc_detail AS B, tbl_custname AS C" _
        & " WHERE A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And (b.t_areacode is null or b.t_areacode='') And (B.T_machinemodel is null or b.T_machinemodel='') And b.t_conflag='N' and a.D_AMCExpiryDate<=" & glblDateConnect & Format(dtpAsDt, glblDateFormat) & glblDateConnect & " and " _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "' and a.t_areacode='" & Trim(txtarea.Tag) & "' and a.t_deptcode='" & Trim(txtdept.Tag) & "'"
End If
   lstactive.ListItems.Clear
   Call doSqlSelect(strsql, adrstocancel)
   If adrstocancel.RecordCount > 0 Then
      adrstocancel.MoveFirst
      lstactive.ListItems.Clear
     ' msfEntryDtl.Row = 1
      introw = 1
     ' msfEntryDtl.Row = introw
      Do While Not adrstocancel.EOF
         Set itmlist = lstactive.ListItems.Add(, , "")
         If optWarranty.Value = True Then
            itmlist.SubItems(1) = Trim(adrstocancel!T_ICNO)
'         ElseIf optService.Value = True Then
'            itmlist.SubItems(1) = Trim(adrstocancel!T_AMCContractNumber)
         End If
         itmlist.SubItems(2) = Trim(adrstocancel!n_recordid)
         If optWarranty.Value = True Then
            itmlist.SubItems(3) = Trim(adrstocancel!t_machinenumber)
            itmlist.SubItems(4) = Format(adrstocancel!d_installdate, glblDateFormat)
            itmlist.SubItems(7) = Trim(adrstocancel!T_ConfigDetails)
            itmlist.SubItems(10) = Trim(adrstocancel!T_Address)
            itmlist.SubItems(14) = Format(adrstocancel!D_WarrantyStDate, glblDateFormat)
            itmlist.SubItems(15) = Format(adrstocancel!D_WarrantyEndDate, glblDateFormat)
         ElseIf optService.Value = True Then
            itmlist.SubItems(3) = Trim(adrstocancel!N_AmcConfigSNo)
            itmlist.SubItems(4) = Format(adrstocancel!D_AMCContractDate, glblDateFormat)
            itmlist.SubItems(7) = Trim(adrstocancel!T_Configuration)
            itmlist.SubItems(10) = Trim(adrstocancel!T_custaddr)
            itmlist.SubItems(13) = Format(adrstocancel!D_amcstartdate, glblDateFormat)
            itmlist.SubItems(14) = Format(adrstocancel!D_amcexpirydate, glblDateFormat)
         End If
         itmlist.SubItems(5) = Trim(adrstocancel!t_vendorname)
         itmlist.SubItems(6) = Trim(adrstocancel!t_machinemodelname)
         itmlist.SubItems(8) = Trim(adrstocancel!T_originatinganame)
         itmlist.SubItems(9) = Trim(adrstocancel!T_supportinganame)

         itmlist.SubItems(11) = Trim(adrstocancel!T_AreaName)
'         If Not IsNull(Trim(adrstocancel!t_deptname)) Then
'            itmlist.SubItems(12) = Trim(adrstocancel!t_deptname)
'         Else
'            itmlist.SubItems(12) = ""
'         End If
         'introw = introw + 1
'         .Row = iLoop
'                 .Col = 1
'                 Set msfEntryDtl.CellPicture = LoadPicture(App.Path & "\PIC\Help.bmp")
                 'Set itmlist.CreateDragImage = mdifrmCSMS.imlClaspAction.ListImages("HelpDtl").Picture
             
         adrstocancel.MoveNext
      Loop
      'msfEntryDtl.Rows = msfEntryDtl.Rows - 1
   Else
      Call doMsgDisplay("ASSL2007")
   End If
Else
   Call doMsgDisplay("ASSL9999", "Select the Customer")
   Exit Sub
End If
End Sub

Private Sub cmdok1_Click()
 For introw = 1 To lstactive.ListItems.count
If opt_war1 = True Then
lstactive.ListItems(introw).Text = "WAR"
ElseIf opt_con1 = True Then
lstactive.ListItems(introw).Text = "CON"

ElseIf opt_upr1 = True Then
lstactive.ListItems(introw).Text = "UPR"
ElseIf opt_cre1 = True Then
lstactive.ListItems(introw).Text = "CRE"
ElseIf opt_ot1 = True Then
lstactive.ListItems(introw).Text = "OT"
ElseIf opt_can = True Then
lstactive.ListItems(introw).Text = "CAN"
'lstactive.ListItems(introw).ListSubItems.
'MsgBox lstactive.ListItems(introw).ListSubItems.count
lstactive.ListItems(introw).ListSubItems(17).Text = txt_cancelremarks1
End If
Next introw
End Sub

Private Sub Form_Load()
'txtOeNo.SetFocus
Call doFormSettings(Me)
Call doGridSet
SSTab1.Tab = 0
add_reas
reas.ListIndex = 0

'reas1.ListIndex = 0
End Sub

Private Sub imgHelpCancel_Click()
Call doSelcancelreason(True)
End Sub

Private Sub imgHelpManage_Click()
    Call doSelCustomer("")
    If lstCustomer.ListItems.count = 0 Then
       Call doMsgDisplay("ASSL2007")
    End If
End Sub

Private Sub lstactive_ItemClick(ByVal Item As MSComctlLib.ListItem)
formopt.Visible = True
Dim strval As String
strval = Item
If Item = "WAR" Then
opt_war = True
ElseIf Item = "CON" Then
opt_con = True
txtamcoeno.Visible = True
Label4.Visible = True
txtamcoeno.Text = Item.SubItems(16)
txtamcoeno.SetFocus
ElseIf Item = "UPR" Then
opt_upr = True
ElseIf Item = "CRE" Then
opt_cre = True
ElseIf Item = "OT" Then
opt_ot = True

Else
Option2.Value = True
Call reason(strval)
txt_cancelremarks.Text = Item.SubItems(17)
End If

End Sub

Private Sub lstCustomer_Click()
txtCustomerName = Trim(lstCustomer.SelectedItem)
txtCustomerName.Tag = Trim(lstCustomer.SelectedItem.ListSubItems(3))
txtarea = Trim(lstCustomer.SelectedItem.ListSubItems(1))
txtarea.Tag = Trim(lstCustomer.SelectedItem.ListSubItems(4))
txtdept = Trim(lstCustomer.SelectedItem.ListSubItems(2))
txtdept.Tag = Trim(lstCustomer.SelectedItem.ListSubItems(5))
lstactive.ListItems.Clear
If Len(Trim(txtCustomerName)) > 0 Then
   Call doGridSet
End If
End Sub

Private Sub msfEntryDtl_Click()
If msfEntryDtl.row > 0 Then
    If msfEntryDtl.Col = 0 Then
       chkCancel.Visible = True
       chkCancel.Top = msfEntryDtl.Top + msfEntryDtl.CellTop
       chkCancel.Height = msfEntryDtl.CellHeight
       chkCancel.Width = msfEntryDtl.CellWidth
       chkCancel.Left = msfEntryDtl.Left + msfEntryDtl.CellLeft
       chkCancel.Value = 0
       If chkCancel.Enabled = True And chkCancel.Visible = True Then chkCancel.SetFocus
    Else
       chkCancel.Visible = False
    End If
End If
End Sub

Private Sub opt_can_Click()
txtamcoenoup = ""
txtamcoenoup.Visible = False
Label5.Visible = False
txt_cancelremarks1.Visible = True
Label9.Visible = True
End Sub

Private Sub opt_con_Click()
txtamcoeno = ""
txtamcoeno.Visible = True
Label4.Visible = True
txtamcoeno.SetFocus
txt_cancelremarks = ""
txt_cancelremarks.Visible = False
Label8.Visible = False
End Sub

Private Sub opt_con1_Click()
txtamcoenoup = ""
txtamcoenoup.Visible = True
Label5.Visible = True
txtamcoenoup.SetFocus
txt_cancelremarks1.Visible = False
Label9.Visible = False
End Sub

Private Sub opt_cre_Click()
txtamcoeno = ""
txtamcoeno.Visible = False
Label4.Visible = False
txt_cancelremarks = ""
txt_cancelremarks.Visible = False
Label8.Visible = False
End Sub

Private Sub opt_cre1_Click()
txtamcoenoup = ""
txtamcoenoup.Visible = False
Label5.Visible = False
txt_cancelremarks1.Visible = False
Label9.Visible = False
End Sub

Private Sub opt_ot_Click()
txtamcoeno = ""
txtamcoeno.Visible = False
Label4.Visible = False
txt_cancelremarks = ""
txt_cancelremarks.Visible = False
Label8.Visible = False
End Sub

Private Sub opt_ot1_Click()
txtamcoenoup = ""
txtamcoenoup.Visible = False
Label5.Visible = False
txt_cancelremarks1.Visible = False
Label9.Visible = False
End Sub

Private Sub opt_upr_Click()
txtamcoeno = ""
txtamcoeno.Visible = False
Label4.Visible = False
txt_cancelremarks = ""
txt_cancelremarks.Visible = False
Label8.Visible = False
End Sub

Private Sub opt_upr1_Click()
txtamcoenoup = ""
txtamcoenoup.Visible = False
Label5.Visible = False
txt_cancelremarks1.Visible = False
Label9.Visible = False
End Sub

Private Sub opt_war_Click()
txtamcoeno = ""
txtamcoeno.Visible = False
Label4.Visible = False
txt_cancelremarks = ""
txt_cancelremarks.Visible = False
Label8.Visible = False
End Sub

Private Sub opt_war1_Click()
txtamcoenoup = ""
txtamcoenoup.Visible = False
Label5.Visible = False
txt_cancelremarks1.Visible = False
Label9.Visible = False
End Sub

Private Sub Option1_Click()
txtamcoenoup = ""
txtamcoenoup.Visible = False
Label5.Visible = False

End Sub

Private Sub Option2_Click()
txtamcoeno = ""
txtamcoeno.Visible = False
Label4.Visible = False
txt_cancelremarks.Visible = True
Label8.Visible = True
End Sub

Private Sub optService_Click()
Call doclearform
End Sub

Private Sub optWarranty_Click()
Call doclearform
End Sub



Private Sub reas1_Change()
'txt_cancelremarks.Visible = True
End Sub

Private Sub reas1_Click()

Label8.Visible = True
txt_cancelremarks.Visible = True
txt_cancelremarks.SetFocus

End Sub

Private Sub txt_mcno_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Call loadlistnew
End If
End Sub

Private Sub txtamcoenoup_Change()
'lstactive.SelectedItem.SubItems(16) = txtamcoeno.Text
Dim introw As Integer
For introw = 1 To lstactive.ListItems.count
lstactive.ListItems(introw).ListSubItems(16).Text = txtamcoenoup.Text
' strsql = "update tbl_installation_oldconfiguration set t_conver ='" & lstactive.ListItems(introw).Text & "', t_amcoe = '" & lstactive.ListItems(introw).SubItems(16) & "' where n_recordid = " & lstactive.ListItems(introw).SubItems(2) & " and n_icconfigno = " & lstactive.ListItems(introw).SubItems(3) & ""
'         Call doSqlUpdate(strsql)

   Next introw
End Sub

Private Sub txtcustsearch_Change()
Call doSelCustomer(" and c.t_custname like '" & Trim(txtcustsearch) & "%'")
If lstCustomer.ListItems.count = 0 Then
   Call doMsgDisplay("ASSL2007")
End If
End Sub

Private Sub txtcustsearch_KeyDown(KeyCode As Integer, Shift As Integer)
Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtoeno_KeyPress(KeyAscii As Integer)

Dim strsql As String
Dim adrsoelist As New ADODB.Recordset
If KeyAscii = 13 Then
    If Len(txtoeno) > 0 Then
        strsql = "SELECT distinct t_custname,T_AreaName,T_DeptName,T_CustCode,T_AreaCode,T_DeptCode from tbl_installation where T_OENO = '" & Trim(txtoeno) & "'"
        Call doSqlSelect(strsql, adrsoelist)
        If adrsoelist.RecordCount > 0 Then
        txtCustomerName = adrsoelist!T_CustName
        txtCustomerName.Tag = adrsoelist!t_custcode
        txtarea = adrsoelist!T_AreaName
        txtarea.Tag = adrsoelist!T_AreaCode
        txtdept = adrsoelist!T_DeptName
        txtdept.Tag = adrsoelist!T_DeptCode
        Call loadlist
        Else
        MsgBox "No Data Found"
        txtoeno = ""
        End If
        
    End If
End If

End Sub

Private Sub loadlistnew()
Dim strsql As String
Dim introw As Integer
Dim itmlist As ListItem
Dim adrstocancel As New ADODB.Recordset
If Len(Trim(txtCustomerName)) > 0 Then
strsql = ""
strsql1 = ""
If optWarranty.Value = True Then
   
        strsql = "SELECT '' as T_cancel_desc,b.t_amcoe,b.T_MachineNumber,b.t_conver,a.T_ICNo, a.N_recordid, b.N_ICConfigNo, a.D_InstallDate, f.t_vendorname, f.T_machinemodelname, b.T_ConfigDetails, b.T_OriginatingAName, b.t_SupportingANAme, b.T_Address, d.t_areaname, b.D_WarrantyStDate, b.D_WarrantyEndDate " _
        & " FROM tbl_installation AS a, TBL_installation_oldconfiguration AS B, tbl_custname AS C, tbl_custarea AS D, Tbl_machine_model AS f " _
        & " WHERE b.t_conver not in(select T_cancel_reason_code from tbl_cancel_reason_master) and b.T_MachineNumber like '" & txt_mcno & "%' and a.T_OENO ='" & txtoeno & "' and A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And b.t_areacode=d.t_areacode And f.n_recordid=b.T_machinemodel And b.t_conflag='N' and" _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "'" _
        & " Union all SELECT '' as T_cancel_desc,b.t_amcoe,b.T_MachineNumber,b.t_conver,a.T_ICNo, a.N_recordid, b.N_ICConfigNo, a.D_InstallDate, e.t_vendorname, e.T_machinemodelname, b.T_ConfigDetails, b.T_OriginatingAName, b.t_SupportingANAme, b.T_Address, d.t_areaname,b.D_WarrantyStDate, b.D_WarrantyEndDate " _
        & " FROM tbl_installation AS a, TBL_installation_oldconfiguration AS B, tbl_custname AS C, tbl_custarea AS D, Tbl_machine_model AS e " _
        & " WHERE b.t_conver not in(select T_cancel_reason_code from tbl_cancel_reason_master) and b.T_MachineNumber like '" & txt_mcno & "%' and a.T_OENO ='" & txtoeno & "' and  A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And (b.t_areacode is null or b.t_areacode='') And e.n_recordid=b.T_machinemodel And b.t_conflag='N' and " _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "'"
   
   strsql1 = " Union all SELECT g.T_cancel_desc,b.t_amcoe,b.T_MachineNumber,b.t_conver,a.T_ICNo, a.N_recordid, b.N_ICConfigNo, a.D_InstallDate, f.t_vendorname, f.T_machinemodelname, b.T_ConfigDetails, b.T_OriginatingAName, b.t_SupportingANAme, b.T_Address, d.t_areaname, b.D_WarrantyStDate, b.D_WarrantyEndDate " _
        & " FROM tbl_installation AS a, TBL_installation_oldconfiguration AS B, tbl_custname AS C, tbl_custarea AS D, Tbl_machine_model AS f,tbl_cancel_reason_master as g " _
        & " WHERE b.T_MachineNumber like '" & txt_mcno & "%' and b.t_conver=g.T_cancel_reason_code and a.T_OENO ='" & txtoeno & "' and A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And b.t_areacode=d.t_areacode And f.n_recordid=b.T_machinemodel And b.t_conflag='N' and" _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "'" _
        & " Union all SELECT g.T_cancel_desc,b.t_amcoe,b.T_MachineNumber,b.t_conver,a.T_ICNo, a.N_recordid, b.N_ICConfigNo, a.D_InstallDate, e.t_vendorname, e.T_machinemodelname, b.T_ConfigDetails, b.T_OriginatingAName, b.t_SupportingANAme, b.T_Address, d.t_areaname,b.D_WarrantyStDate, b.D_WarrantyEndDate " _
        & " FROM tbl_installation AS a, TBL_installation_oldconfiguration AS B, tbl_custname AS C, tbl_custarea AS D, Tbl_machine_model AS e,tbl_cancel_reason_master as g " _
        & " WHERE b.T_MachineNumber like '" & txt_mcno & "%' and b.t_conver=g.T_cancel_reason_code and a.T_OENO ='" & txtoeno & "' and  A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And (b.t_areacode is null or b.t_areacode='') And e.n_recordid=b.T_machinemodel And b.t_conflag='N' and " _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "'"
        
        strsql = strsql & strsql1
        
  ElseIf optService.Value = True Then
   'strsql = "SELECT a.T_AMCContractNumber, a.N_recordid, b.N_AmcConfigSNo, a.D_AMCContractDate, f.t_vendorname, f.T_machinemodelname, b.T_Configuration, b.T_OriginatingAName, b.t_SupportingANAme, b.T_custaddr, d.t_areaname,  a.D_AMCStartDate, a.D_AMCExpiryDate " _
        & " FROM tbl_amc_header AS a, TBL_amc_detail AS B, tbl_custname AS C, tbl_custarea AS D, Tbl_machine_model AS f" _
        & " WHERE A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And b.t_areacode=d.t_areacode And f.n_recordid=b.T_machinemodel And b.t_conflag='N' and a.d_amcexpirydate<=" & glblDateConnect & Format(dtpAsDt, glblDateFormat) & glblDateConnect & " and" _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "' and a.t_areacode='" & Trim(txtarea.Tag) & "' and a.t_deptcode='" & Trim(txtdept.Tag) & "'" _
        & " Union all SELECT a.T_AMCContractNumber, a.N_recordid, b.N_AmcConfigSNo, a.D_AMCContractDate, '','', b.T_Configuration, b.T_OriginatingAName, b.t_SupportingANAme, b.T_custaddr, d.t_areaname,a.D_AMCStartDate, a.D_AMCExpiryDate " _
        & " FROM tbl_amc_header AS a, TBL_amc_detail AS B, tbl_custname AS C, tbl_custarea AS D" _
        & " WHERE A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And b.t_areacode=d.t_areacode And (b.T_machinemodel is null or b.T_machinemodel='') And b.t_conflag='N' and a.D_AMCExpiryDate<=" & glblDateConnect & Format(dtpAsDt, glblDateFormat) & glblDateConnect & " and " _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "' and a.t_areacode='" & Trim(txtarea.Tag) & "' and a.t_deptcode='" & Trim(txtdept.Tag) & "'" _
        & " Union all SELECT a.T_AMCContractNumber, a.N_recordid, b.N_AmcConfigSNo, a.D_AMCContractDate, e.t_vendorname, e.T_machinemodelname, b.T_Configuration, b.T_OriginatingAName, b.t_SupportingANAme, b.T_custaddr, '',  a.D_AMCStartDate, a.D_AMCExpiryDate " _
        & " FROM tbl_amc_header AS a, TBL_amc_detail AS B, tbl_custname AS C, Tbl_machine_model AS e" _
        & " WHERE A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And (b.t_areacode is null or b.t_areacode='') And e.n_recordid=b.T_machinemodel And b.t_conflag='N' and a.D_AMCexpiryDate<=" & glblDateConnect & Format(dtpAsDt, glblDateFormat) & glblDateConnect & " and " _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "' and a.t_areacode='" & Trim(txtarea.Tag) & "' and a.t_deptcode='" & Trim(txtdept.Tag) & "'" _
        & " Union all SELECT a.T_AMCContractNumber, a.N_recordid, b.N_AmcConfigSNo, a.D_AMCContractDate, '','', b.T_Configuration, b.T_OriginatingAName, b.t_SupportingANAme, b.T_custaddr, '', a.D_AMCStartDate, a.D_AMCExpiryDate " _
        & " FROM tbl_amc_header AS a, TBL_amc_detail AS B, tbl_custname AS C" _
        & " WHERE A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And (b.t_areacode is null or b.t_areacode='') And (B.T_machinemodel is null or b.T_machinemodel='') And b.t_conflag='N' and a.D_AMCExpiryDate<=" & glblDateConnect & Format(dtpAsDt, glblDateFormat) & glblDateConnect & " and " _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "' and a.t_areacode='" & Trim(txtarea.Tag) & "' and a.t_deptcode='" & Trim(txtdept.Tag) & "'"
End If
   lstactive.ListItems.Clear
   Call doSqlSelect(strsql, adrstocancel)
   If adrstocancel.RecordCount > 0 Then
      adrstocancel.MoveFirst
      lstactive.ListItems.Clear
     ' msfEntryDtl.Row = 1
      introw = 1
     ' msfEntryDtl.Row = introw
      Do While Not adrstocancel.EOF
      
If Trim(adrstocancel!t_conver) = "WAR" Then
Set itmlist = lstactive.ListItems.Add(, , Trim(adrstocancel!t_conver))
ElseIf Trim(adrstocancel!t_conver) = "CON" Then
Set itmlist = lstactive.ListItems.Add(, , Trim(adrstocancel!t_conver))
ElseIf Trim(adrstocancel!t_conver) = "UPR" Then
Set itmlist = lstactive.ListItems.Add(, , Trim(adrstocancel!t_conver))
ElseIf Trim(adrstocancel!t_conver) = "CRE" Then
Set itmlist = lstactive.ListItems.Add(, , Trim(adrstocancel!t_conver))
ElseIf Trim(adrstocancel!t_conver) = "OT" Then
Set itmlist = lstactive.ListItems.Add(, , Trim(adrstocancel!t_conver))
Else
Dim strsql5 As String
Dim adds As New ADODB.Recordset
    strsql5 = " Select T_cancel_desc,T_cancel_reason_code FROM Tbl_Cancel_Reason_Master where T_cancel_reason_code='" & Trim(adrstocancel!t_conver) & "' Order By T_cancel_desc "
    Call doSqlSelect(strsql5, adds)
    
Dim ss As String
ss = ""
Do While Not adds.EOF = True
ss = adds(0)
adds.MoveNext
Loop
If Trim(ss) = "" Then
Set itmlist = lstactive.ListItems.Add(, , ss)
Else
Set itmlist = lstactive.ListItems.Add(, , ss)
End If
adds.Close
End If
         
         If optWarranty.Value = True Then
            itmlist.SubItems(1) = Trim(adrstocancel!T_ICNO)
'         ElseIf optService.Value = True Then
'            itmlist.SubItems(1) = Trim(adrstocancel!T_AMCContractNumber)
         End If
         itmlist.SubItems(2) = Trim(adrstocancel!n_recordid)
         If optWarranty.Value = True Then
             'itemlist.SubItems(0) = Trim(adrstocancel!t_conver)
            itmlist.SubItems(3) = Trim(adrstocancel!n_icconfigno)
            itmlist.SubItems(4) = Trim(adrstocancel!t_machinenumber)
            
            itmlist.SubItems(5) = Format(adrstocancel!d_installdate, glblDateFormat)
            itmlist.SubItems(8) = Trim(adrstocancel!T_ConfigDetails)
            itmlist.SubItems(11) = Trim(adrstocancel!T_Address)
            itmlist.SubItems(14) = Format(adrstocancel!D_WarrantyStDate, glblDateFormat)
            itmlist.SubItems(15) = Format(adrstocancel!D_WarrantyEndDate, glblDateFormat)
           If Len(Trim(adrstocancel!t_amcoe)) > 0 Then
            itmlist.SubItems(16) = adrstocancel!t_amcoe
           Else
            itmlist.SubItems(16) = ""
             End If
            
         ElseIf optService.Value = True Then
            itmlist.SubItems(3) = Trim(adrstocancel!N_AmcConfigSNo)
            itmlist.SubItems(4) = Format(adrstocancel!D_AMCContractDate, glblDateFormat)
            itmlist.SubItems(7) = Trim(adrstocancel!T_Configuration)
            itmlist.SubItems(10) = Trim(adrstocancel!T_custaddr)
            itmlist.SubItems(13) = Format(adrstocancel!D_amcstartdate, glblDateFormat)
            itmlist.SubItems(14) = Format(adrstocancel!D_amcexpirydate, glblDateFormat)
         End If
         itmlist.SubItems(6) = Trim(adrstocancel!t_vendorname)
         itmlist.SubItems(7) = Trim(adrstocancel!t_machinemodelname)
         itmlist.SubItems(9) = Trim(adrstocancel!T_originatinganame)
         itmlist.SubItems(10) = Trim(adrstocancel!T_supportinganame)

         itmlist.SubItems(12) = Trim(adrstocancel!T_AreaName)
'         If Not IsNull(Trim(adrstocancel!t_deptname)) Then
'            itmlist.SubItems(12) = Trim(adrstocancel!t_deptname)
'         Else
'            itmlist.SubItems(12) = ""
'         End If
         'introw = introw + 1
         adrstocancel.MoveNext
      Loop
      'msfEntryDtl.Rows = msfEntryDtl.Rows - 1
   Else
      Call doMsgDisplay("ASSL2007")
      Call loadlist
   End If
Else

   'Call doMsgDisplay("ASSL9999", "Select the Customer")
   Exit Sub
End If
End Sub
Private Sub loadlist()
Dim strsql As String
Dim strsql1 As String
Dim introw As Integer
Dim itmlist As ListItem
Dim adrstocancel As New ADODB.Recordset
If Len(Trim(txtCustomerName)) > 0 Then
strsql = ""
strsql1 = ""
If optWarranty.Value = True Then

'strsql = "SELECT b.t_cancelrem,'' as T_cancel_desc,b.t_amcoe,b.T_MachineNumber,b.t_conver,a.T_ICNo, a.N_recordid, b.N_ICConfigNo, a.D_InstallDate, f.t_vendorname, f.T_machinemodelname, b.T_ConfigDetails, b.T_OriginatingAName, b.t_SupportingANAme, b.T_Address, d.t_areaname, b.D_WarrantyStDate, b.D_WarrantyEndDate " _
'        & " FROM tbl_installation AS a, TBL_installation_oldconfiguration AS B, tbl_custname AS C, tbl_custarea AS D, Tbl_machine_model AS f " _
'        & " WHERE b.t_conver not in(select T_cancel_reason_code from tbl_cancel_reason_master) and a.T_OENO ='" & txtoeno & "' and A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And b.t_areacode=d.t_areacode And f.n_recordid=b.T_machinemodel And b.t_conflag='N' and" _
'        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "'" _
'        & " Union all
strsql = " SELECT  b.t_cancelrem,'' as T_cancel_desc,b.t_amcoe,b.T_MachineNumber,b.t_conver,a.T_ICNo, a.N_recordid, b.N_ICConfigNo, a.D_InstallDate, e.t_vendorname, e.T_machinemodelname, b.T_ConfigDetails, b.T_OriginatingAName, b.t_SupportingANAme, b.T_Address, d.t_areaname,b.D_WarrantyStDate, b.D_WarrantyEndDate " _
        & " FROM tbl_installation AS a, TBL_installation_oldconfiguration AS B, tbl_custname AS C, tbl_custarea AS D, Tbl_machine_model AS e " _
        & " WHERE  a.T_OENO ='" & txtoeno & "' and  A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And e.n_recordid=b.T_machinemodel And b.t_conflag='N' and " _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "'"
   
'   strsql1 = " Union all SELECT  b.t_cancelrem,g.T_cancel_desc,b.t_amcoe,b.T_MachineNumber,b.t_conver,a.T_ICNo, a.N_recordid, b.N_ICConfigNo, a.D_InstallDate, f.t_vendorname, f.T_machinemodelname, b.T_ConfigDetails, b.T_OriginatingAName, b.t_SupportingANAme, b.T_Address, d.t_areaname, b.D_WarrantyStDate, b.D_WarrantyEndDate " _
'        & " FROM tbl_installation AS a, TBL_installation_oldconfiguration AS B, tbl_custname AS C, tbl_custarea AS D, Tbl_machine_model AS f,tbl_cancel_reason_master as g " _
'        & " WHERE b.t_conver=g.T_cancel_reason_code and a.T_OENO ='" & txtoeno & "' and A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And b.t_areacode=d.t_areacode And f.n_recordid=b.T_machinemodel And b.t_conflag='N' and" _
'        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "'" _
'        & " Union all SELECT  b.t_cancelrem,g.T_cancel_desc,b.t_amcoe,b.T_MachineNumber,b.t_conver,a.T_ICNo, a.N_recordid, b.N_ICConfigNo, a.D_InstallDate, e.t_vendorname, e.T_machinemodelname, b.T_ConfigDetails, b.T_OriginatingAName, b.t_SupportingANAme, b.T_Address, d.t_areaname,b.D_WarrantyStDate, b.D_WarrantyEndDate " _
'        & " FROM tbl_installation AS a, TBL_installation_oldconfiguration AS B, tbl_custname AS C, tbl_custarea AS D, Tbl_machine_model AS e,tbl_cancel_reason_master as g " _
'        & " WHERE b.t_conver=g.T_cancel_reason_code and a.T_OENO ='" & txtoeno & "' and  A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And (b.t_areacode is null or b.t_areacode='') And e.n_recordid=b.T_machinemodel And b.t_conflag='N' and " _
'        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "'"
'
        'strsql = strsql & strsql1
        'select * from tbl_installation
        
  ElseIf optService.Value = True Then
   strsql = "SELECT a.T_AMCContractNumber, a.N_recordid, b.N_AmcConfigSNo, a.D_AMCContractDate, f.t_vendorname, f.T_machinemodelname, b.T_Configuration, b.T_OriginatingAName, b.t_SupportingANAme, b.T_custaddr, d.t_areaname,  a.D_AMCStartDate, a.D_AMCExpiryDate " _
        & " FROM tbl_amc_header AS a, TBL_amc_detail AS B, tbl_custname AS C, tbl_custarea AS D, Tbl_machine_model AS f" _
        & " WHERE A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And b.t_areacode=d.t_areacode And f.n_recordid=b.T_machinemodel And b.t_conflag='N' and a.d_amcexpirydate<=" & glblDateConnect & Format(dtpAsDt, glblDateFormat) & glblDateConnect & " and" _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "' and a.t_areacode='" & Trim(txtarea.Tag) & "' and a.t_deptcode='" & Trim(txtdept.Tag) & "'" _
        & " Union all SELECT  a.T_AMCContractNumber, a.N_recordid, b.N_AmcConfigSNo, a.D_AMCContractDate, '','', b.T_Configuration, b.T_OriginatingAName, b.t_SupportingANAme, b.T_custaddr, d.t_areaname,a.D_AMCStartDate, a.D_AMCExpiryDate " _
        & " FROM tbl_amc_header AS a, TBL_amc_detail AS B, tbl_custname AS C, tbl_custarea AS D" _
        & " WHERE A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And b.t_areacode=d.t_areacode And (b.T_machinemodel is null or b.T_machinemodel='') And b.t_conflag='N' and a.D_AMCExpiryDate<=" & glblDateConnect & Format(dtpAsDt, glblDateFormat) & glblDateConnect & " and " _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "' and a.t_areacode='" & Trim(txtarea.Tag) & "' and a.t_deptcode='" & Trim(txtdept.Tag) & "'" _
        & " Union all SELECT  a.T_AMCContractNumber, a.N_recordid, b.N_AmcConfigSNo, a.D_AMCContractDate, e.t_vendorname, e.T_machinemodelname, b.T_Configuration, b.T_OriginatingAName, b.t_SupportingANAme, b.T_custaddr, '',  a.D_AMCStartDate, a.D_AMCExpiryDate " _
        & " FROM tbl_amc_header AS a, TBL_amc_detail AS B, tbl_custname AS C, Tbl_machine_model AS e" _
        & " WHERE A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And (b.t_areacode is null or b.t_areacode='') And e.n_recordid=b.T_machinemodel And b.t_conflag='N' and a.D_AMCexpiryDate<=" & glblDateConnect & Format(dtpAsDt, glblDateFormat) & glblDateConnect & " and " _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "' and a.t_areacode='" & Trim(txtarea.Tag) & "' and a.t_deptcode='" & Trim(txtdept.Tag) & "'" _
        & " Union all SELECT  a.T_AMCContractNumber, a.N_recordid, b.N_AmcConfigSNo, a.D_AMCContractDate, '','', b.T_Configuration, b.T_OriginatingAName, b.t_SupportingANAme, b.T_custaddr, '', a.D_AMCStartDate, a.D_AMCExpiryDate " _
        & " FROM tbl_amc_header AS a, TBL_amc_detail AS B, tbl_custname AS C" _
        & " WHERE A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And (b.t_areacode is null or b.t_areacode='') And (B.T_machinemodel is null or b.T_machinemodel='') And b.t_conflag='N' and a.D_AMCExpiryDate<=" & glblDateConnect & Format(dtpAsDt, glblDateFormat) & glblDateConnect & " and " _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "' and a.t_areacode='" & Trim(txtarea.Tag) & "' and a.t_deptcode='" & Trim(txtdept.Tag) & "'"
End If
   lstactive.ListItems.Clear
   Call doSqlSelect(strsql, adrstocancel)
   If adrstocancel.RecordCount > 0 Then
      adrstocancel.MoveFirst
      lstactive.ListItems.Clear
     ' msfEntryDtl.Row = 1
      introw = 1
     ' msfEntryDtl.Row = introw
      Do While Not adrstocancel.EOF
If Trim(adrstocancel!t_conver) = "WAR" Then
Set itmlist = lstactive.ListItems.Add(, , Trim(adrstocancel!t_conver))
ElseIf Trim(adrstocancel!t_conver) = "CON" Then
Set itmlist = lstactive.ListItems.Add(, , Trim(adrstocancel!t_conver))
ElseIf Trim(adrstocancel!t_conver) = "UPR" Then
Set itmlist = lstactive.ListItems.Add(, , Trim(adrstocancel!t_conver))
ElseIf Trim(adrstocancel!t_conver) = "CRE" Then
Set itmlist = lstactive.ListItems.Add(, , Trim(adrstocancel!t_conver))
ElseIf Trim(adrstocancel!t_conver) = "OT" Then
Set itmlist = lstactive.ListItems.Add(, , Trim(adrstocancel!t_conver))
Else
Dim strsql5 As String
Dim adds As New ADODB.Recordset
    strsql5 = " Select T_cancel_desc,T_cancel_reason_code FROM Tbl_Cancel_Reason_Master where T_cancel_reason_code='" & Trim(adrstocancel!t_conver) & "' Order By T_cancel_desc "
    Call doSqlSelect(strsql5, adds)
    
Dim ss As String
ss = ""
Do While Not adds.EOF = True
ss = adds(0)
adds.MoveNext
Loop
If Trim(ss) = "" Then
Set itmlist = lstactive.ListItems.Add(, , ss)
Else
Set itmlist = lstactive.ListItems.Add(, , ss)
End If
adds.Close
End If
         If optWarranty.Value = True Then
            itmlist.SubItems(1) = Trim(adrstocancel!T_ICNO)
'         ElseIf optService.Value = True Then
'            itmlist.SubItems(1) = Trim(adrstocancel!T_AMCContractNumber)
         End If
         itmlist.SubItems(2) = Trim(adrstocancel!n_recordid)
         If optWarranty.Value = True Then
             'itemlist.SubItems(0) = Trim(adrstocancel!t_conver)
            itmlist.SubItems(3) = Trim(adrstocancel!n_icconfigno)
            itmlist.SubItems(4) = Trim(adrstocancel!t_machinenumber)
            
            itmlist.SubItems(5) = Format(adrstocancel!d_installdate, glblDateFormat)
            itmlist.SubItems(8) = Trim(adrstocancel!T_ConfigDetails)
            itmlist.SubItems(11) = Trim(adrstocancel!T_Address)
            itmlist.SubItems(14) = Format(adrstocancel!D_WarrantyStDate, glblDateFormat)
            itmlist.SubItems(15) = Format(adrstocancel!D_WarrantyEndDate, glblDateFormat)
           If Len(Trim(adrstocancel!t_amcoe)) > 0 Then
            itmlist.SubItems(16) = adrstocancel!t_amcoe
           Else
            itmlist.SubItems(16) = ""
             End If
             
              If Len(Trim(adrstocancel!t_cancelrem)) > 0 Then
            itmlist.SubItems(17) = adrstocancel!t_cancelrem
           Else
            itmlist.SubItems(17) = ""
             End If
         ElseIf optService.Value = True Then
            itmlist.SubItems(3) = Trim(adrstocancel!N_AmcConfigSNo)
            itmlist.SubItems(4) = Format(adrstocancel!D_AMCContractDate, glblDateFormat)
            itmlist.SubItems(7) = Trim(adrstocancel!T_Configuration)
            itmlist.SubItems(10) = Trim(adrstocancel!T_custaddr)
            itmlist.SubItems(13) = Format(adrstocancel!D_amcstartdate, glblDateFormat)
            itmlist.SubItems(14) = Format(adrstocancel!D_amcexpirydate, glblDateFormat)
         End If
         itmlist.SubItems(6) = Trim(adrstocancel!t_vendorname)
         itmlist.SubItems(7) = Trim(adrstocancel!t_machinemodelname)
         itmlist.SubItems(9) = Trim(adrstocancel!T_originatinganame)
         itmlist.SubItems(10) = Trim(adrstocancel!T_supportinganame)

         itmlist.SubItems(12) = Trim(adrstocancel!T_AreaName)
'         If Not IsNull(Trim(adrstocancel!t_deptname)) Then
'            itmlist.SubItems(12) = Trim(adrstocancel!t_deptname)
'         Else
'            itmlist.SubItems(12) = ""
'         End If
         'introw = introw + 1
         adrstocancel.MoveNext
      Loop
      'msfEntryDtl.Rows = msfEntryDtl.Rows - 1
   Else
      Call doMsgDisplay("ASSL2007")
   End If
Else
   Call doMsgDisplay("ASSL9999", "Select the Customer")
   Exit Sub
End If
End Sub


