VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{3DF2AE33-26A8-11D4-BDD2-00104BFEC09F}#7.0#0"; "SMTP.ocx"
Begin VB.MDIForm mdifrmCSMS 
   Appearance      =   0  'Flat
   BackColor       =   &H8000000C&
   Caption         =   "CSMS"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   Icon            =   "mdifrmCSMS.frx":0000
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.Timer Timer2 
      Interval        =   10000
      Left            =   11280
      Top             =   7440
   End
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      Height          =   8655
      Left            =   0
      ScaleHeight     =   8595
      ScaleWidth      =   4620
      TabIndex        =   0
      Top             =   0
      Width           =   4680
      Begin VB.PictureBox Picture4 
         BackColor       =   &H80000009&
         BorderStyle     =   0  'None
         Height          =   6975
         Left            =   9240
         Picture         =   "mdifrmCSMS.frx":000C
         ScaleHeight     =   6975
         ScaleWidth      =   2895
         TabIndex        =   23
         Top             =   1920
         Width           =   2895
      End
      Begin VB.PictureBox Picture3 
         BackColor       =   &H80000005&
         BorderStyle     =   0  'None
         Height          =   2895
         Left            =   5880
         Picture         =   "mdifrmCSMS.frx":57BA
         ScaleHeight     =   2895
         ScaleWidth      =   3375
         TabIndex        =   22
         Top             =   2880
         Width           =   3375
      End
      Begin VB.PictureBox Picture2 
         BackColor       =   &H80000009&
         BorderStyle     =   0  'None
         Height          =   3255
         Left            =   5880
         Picture         =   "mdifrmCSMS.frx":83FB
         ScaleHeight     =   3255
         ScaleWidth      =   3375
         TabIndex        =   21
         Top             =   5640
         Width           =   3375
      End
      Begin VB.PictureBox Picture5 
         BackColor       =   &H80000009&
         BorderStyle     =   0  'None
         Height          =   1095
         Left            =   5880
         Picture         =   "mdifrmCSMS.frx":B789
         ScaleHeight     =   1095
         ScaleWidth      =   3495
         TabIndex        =   20
         Top             =   1920
         Width           =   3495
      End
      Begin SMTPControl.SMTP SMTP1 
         Left            =   2880
         Top             =   840
         _ExtentX        =   1296
         _ExtentY        =   873
         Server          =   ""
         Port            =   ""
         Username        =   ""
         Password        =   ""
         SendTo          =   ""
         CC              =   ""
         BCC             =   ""
         MailFrom        =   ""
         Charset         =   ""
         MailDate        =   ""
         MessageSubject  =   ""
         MessageText     =   ""
         MessageHTML     =   ""
      End
      Begin VB.Frame Frame5 
         Appearance      =   0  'Flat
         Caption         =   "ADMIN"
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
         Height          =   2520
         Left            =   120
         TabIndex        =   17
         Top             =   5400
         Width           =   2610
         Begin MSComctlLib.ListView lstAdmin 
            Height          =   1935
            Left            =   120
            TabIndex        =   18
            Top             =   360
            Width           =   2385
            _ExtentX        =   4207
            _ExtentY        =   3413
            View            =   3
            LabelEdit       =   1
            LabelWrap       =   -1  'True
            HideSelection   =   -1  'True
            HideColumnHeaders=   -1  'True
            FullRowSelect   =   -1  'True
            GridLines       =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   -2147483633
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            NumItems        =   2
            BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               Text            =   " "
               Object.Width           =   4057
            EndProperty
            BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   1
               Text            =   " "
               Object.Width           =   0
            EndProperty
         End
      End
      Begin VB.CommandButton cmdDesign 
         Enabled         =   0   'False
         Height          =   2775
         Index           =   4
         Left            =   40
         TabIndex        =   19
         Top             =   5280
         Width           =   2835
      End
      Begin VB.Frame Frame4 
         Appearance      =   0  'Flat
         Caption         =   "INVENTORY"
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
         Height          =   2760
         Left            =   9260
         TabIndex        =   14
         Top             =   2040
         Visible         =   0   'False
         Width           =   2610
         Begin MSComctlLib.ListView lstInventory 
            Height          =   2295
            Left            =   105
            TabIndex        =   15
            Top             =   360
            Width           =   2445
            _ExtentX        =   4313
            _ExtentY        =   4048
            View            =   3
            LabelEdit       =   1
            LabelWrap       =   -1  'True
            HideSelection   =   -1  'True
            HideColumnHeaders=   -1  'True
            FullRowSelect   =   -1  'True
            GridLines       =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   -2147483633
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            NumItems        =   2
            BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               Text            =   " "
               Object.Width           =   4057
            EndProperty
            BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   1
               Text            =   " "
               Object.Width           =   0
            EndProperty
         End
      End
      Begin VB.CommandButton cmdDesign 
         Enabled         =   0   'False
         Height          =   3015
         Index           =   3
         Left            =   9140
         TabIndex        =   16
         Top             =   1920
         Visible         =   0   'False
         Width           =   2800
      End
      Begin VB.Frame Frame3 
         Appearance      =   0  'Flat
         Caption         =   "CALL HANDLING"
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
         Height          =   5880
         Left            =   6200
         TabIndex        =   12
         Top             =   2040
         Visible         =   0   'False
         Width           =   2610
         Begin MSComctlLib.ListView lstCall 
            Height          =   5415
            Left            =   120
            TabIndex        =   13
            Top             =   360
            Width           =   2385
            _ExtentX        =   4207
            _ExtentY        =   9551
            View            =   3
            LabelEdit       =   1
            LabelWrap       =   -1  'True
            HideSelection   =   -1  'True
            HideColumnHeaders=   -1  'True
            FullRowSelect   =   -1  'True
            GridLines       =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   -2147483633
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            NumItems        =   2
            BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               Object.Width           =   4057
            EndProperty
            BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   1
               Text            =   " "
               Object.Width           =   0
            EndProperty
         End
      End
      Begin VB.CommandButton cmdDesign 
         Enabled         =   0   'False
         Height          =   6135
         Index           =   2
         Left            =   6075
         TabIndex        =   11
         Top             =   1920
         Visible         =   0   'False
         Width           =   2835
      End
      Begin VB.Frame Frame2 
         Appearance      =   0  'Flat
         Caption         =   "BILLING"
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
         Height          =   2760
         Left            =   9260
         TabIndex        =   9
         Top             =   5160
         Visible         =   0   'False
         Width           =   2610
         Begin MSComctlLib.ListView lstBilling 
            Height          =   2055
            Left            =   120
            TabIndex        =   10
            Top             =   360
            Width           =   2445
            _ExtentX        =   4313
            _ExtentY        =   3625
            View            =   3
            LabelEdit       =   1
            LabelWrap       =   -1  'True
            HideSelection   =   -1  'True
            HideColumnHeaders=   -1  'True
            FullRowSelect   =   -1  'True
            GridLines       =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   -2147483633
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            NumItems        =   2
            BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               Text            =   " "
               Object.Width           =   4057
            EndProperty
            BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   1
               Text            =   " "
               Object.Width           =   0
            EndProperty
         End
      End
      Begin VB.CommandButton cmdDesign 
         Enabled         =   0   'False
         Height          =   3015
         Index           =   1
         Left            =   9140
         TabIndex        =   8
         Top             =   5040
         Visible         =   0   'False
         Width           =   2800
      End
      Begin VB.Frame Frame1 
         Appearance      =   0  'Flat
         Caption         =   "INSTALLATION/AMC"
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
         Height          =   5880
         Left            =   3180
         TabIndex        =   6
         Top             =   2040
         Width           =   2610
         Begin MSComctlLib.ListView lstContract 
            Height          =   5415
            Left            =   120
            TabIndex        =   7
            Top             =   360
            Width           =   2385
            _ExtentX        =   4207
            _ExtentY        =   9551
            View            =   3
            LabelEdit       =   1
            LabelWrap       =   -1  'True
            HideSelection   =   -1  'True
            HideColumnHeaders=   -1  'True
            FullRowSelect   =   -1  'True
            GridLines       =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   -2147483633
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            NumItems        =   2
            BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               Text            =   " "
               Object.Width           =   4057
            EndProperty
            BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   1
               Text            =   " "
               Object.Width           =   0
            EndProperty
         End
      End
      Begin VB.CommandButton cmdDesign 
         Enabled         =   0   'False
         Height          =   6135
         Index           =   0
         Left            =   3060
         TabIndex        =   5
         Top             =   1920
         Width           =   2835
      End
      Begin VB.Frame fraMaster 
         Appearance      =   0  'Flat
         Caption         =   "MASTER"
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
         Height          =   3000
         Left            =   120
         TabIndex        =   2
         Top             =   2040
         Width           =   2610
         Begin MSComctlLib.ListView lstMaster 
            Height          =   2655
            Left            =   120
            TabIndex        =   4
            Top             =   285
            Width           =   2385
            _ExtentX        =   4207
            _ExtentY        =   4683
            View            =   3
            LabelEdit       =   1
            LabelWrap       =   -1  'True
            HideSelection   =   -1  'True
            HideColumnHeaders=   -1  'True
            FullRowSelect   =   -1  'True
            GridLines       =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   -2147483633
            Appearance      =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Verdana"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            NumItems        =   2
            BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               Text            =   " "
               Object.Width           =   4057
            EndProperty
            BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   1
               Text            =   " "
               Object.Width           =   0
            EndProperty
         End
      End
      Begin VB.CommandButton cmdDesign 
         Enabled         =   0   'False
         Height          =   3255
         Index           =   7
         Left            =   40
         TabIndex        =   3
         Top             =   1920
         Width           =   2835
      End
      Begin VB.Timer Timer1 
         Interval        =   2000
         Left            =   0
         Top             =   7440
      End
      Begin MSComctlLib.StatusBar staCsms 
         Height          =   255
         Left            =   0
         TabIndex        =   1
         Top             =   8040
         Width           =   12120
         _ExtentX        =   21378
         _ExtentY        =   450
         _Version        =   393216
         BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
            NumPanels       =   4
            BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
               Object.Width           =   11113
               MinWidth        =   11113
            EndProperty
            BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
               Object.Width           =   3528
               MinWidth        =   3528
               Text            =   "User"
               TextSave        =   "User"
            EndProperty
            BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
               Object.Width           =   2646
               MinWidth        =   2646
               Text            =   "Access Level"
               TextSave        =   "Access Level"
            EndProperty
            BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
               Object.Width           =   3704
               MinWidth        =   3704
               Text            =   "Date And Time"
               TextSave        =   "Date And Time"
            EndProperty
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSComctlLib.ImageList imlOwn 
         Left            =   600
         Top             =   7320
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   21
         ImageHeight     =   20
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   4
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":CD64
               Key             =   "FlexiHelp"
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":D06A
               Key             =   "Allotted"
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":D6D1
               Key             =   "Line"
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":DA27
               Key             =   "WIP"
            EndProperty
         EndProperty
      End
      Begin MSComctlLib.ImageList imlClaspAction 
         Left            =   1320
         Top             =   7320
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   62
         ImageHeight     =   21
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   51
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":E015
               Key             =   "Insert"
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":E12C
               Key             =   "Update"
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":E473
               Key             =   "statewise"
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":E5CD
               Key             =   "Upload"
            EndProperty
            BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":E6E9
               Key             =   "Noted"
            EndProperty
            BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":E7F5
               Key             =   "Send"
            EndProperty
            BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":E8EF
               Key             =   "Start"
            EndProperty
            BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":E9FC
               Key             =   "Go"
            EndProperty
            BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":EAD4
               Key             =   "Modify"
            EndProperty
            BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":EBF1
               Key             =   "Delete"
            EndProperty
            BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":ECFE
               Key             =   "Component"
            EndProperty
            BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":EE7C
               Key             =   "View"
            EndProperty
            BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":EF75
               Key             =   "Print"
            EndProperty
            BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":F07C
               Key             =   "Close"
            EndProperty
            BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":F179
               Key             =   "New UserId"
            EndProperty
            BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":F2A7
               Key             =   "Password"
            EndProperty
            BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":F414
               Key             =   "Expire Id"
            EndProperty
            BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":F556
               Key             =   "Block Id"
            EndProperty
            BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":F696
               Key             =   "Cancel"
            EndProperty
            BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":F7A9
               Key             =   "Ok"
            EndProperty
            BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":F87F
               Key             =   "Reset"
            EndProperty
            BeginProperty ListImage22 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":F97A
               Key             =   "Search"
            EndProperty
            BeginProperty ListImage23 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":FA94
               Key             =   "Disable"
            EndProperty
            BeginProperty ListImage24 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":FBBD
               Key             =   "FMoon"
            EndProperty
            BeginProperty ListImage25 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":1000F
               Key             =   "Moon"
            EndProperty
            BeginProperty ListImage26 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":10461
               Key             =   "UnBlock Id"
            EndProperty
            BeginProperty ListImage27 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":105D8
               Key             =   "HelpButton"
            EndProperty
            BeginProperty ListImage28 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":10B72
               Key             =   "As on Date"
            EndProperty
            BeginProperty ListImage29 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":10CC9
               Key             =   "Bill Cancel"
            EndProperty
            BeginProperty ListImage30 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":10DAA
               Key             =   "Customer"
            EndProperty
            BeginProperty ListImage31 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":10F09
               Key             =   "Family"
            EndProperty
            BeginProperty ListImage32 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":1101D
               Key             =   "Invoice Cancel"
            EndProperty
            BeginProperty ListImage33 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":1113B
               Key             =   "Month End"
            EndProperty
            BeginProperty ListImage34 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":112B6
               Key             =   "Next"
            EndProperty
            BeginProperty ListImage35 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":113AB
               Key             =   "Order Cancel"
            EndProperty
            BeginProperty ListImage36 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":114B7
               Key             =   "Proforma"
            EndProperty
            BeginProperty ListImage37 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":11621
               Key             =   "Today"
            EndProperty
            BeginProperty ListImage38 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":11740
               Key             =   "Tomorrow"
            EndProperty
            BeginProperty ListImage39 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":118C7
               Key             =   "Item"
            EndProperty
            BeginProperty ListImage40 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":119CB
               Key             =   "Mail"
            EndProperty
            BeginProperty ListImage41 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":11ABB
               Key             =   "Map"
            EndProperty
            BeginProperty ListImage42 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":11BA6
               Key             =   "Movement"
            EndProperty
            BeginProperty ListImage43 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":11D0A
               Key             =   "Projection"
            EndProperty
            BeginProperty ListImage44 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":11E7D
               Key             =   "Repair"
            EndProperty
            BeginProperty ListImage45 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":11FAA
               Key             =   "Summary"
            EndProperty
            BeginProperty ListImage46 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":1210C
               Key             =   "Testing"
            EndProperty
            BeginProperty ListImage47 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":1223B
               Key             =   "Citywise"
            EndProperty
            BeginProperty ListImage48 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":12378
               Key             =   "Statewise"
            EndProperty
            BeginProperty ListImage49 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":124D2
               Key             =   "Insert or Update"
            EndProperty
            BeginProperty ListImage50 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":1292E
               Key             =   "Navigation"
            EndProperty
            BeginProperty ListImage51 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "mdifrmCSMS.frx":12D8A
               Key             =   "HelpDtl"
            EndProperty
         EndProperty
      End
   End
End
Attribute VB_Name = "mdifrmCSMS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Program for MDI Form
'Date Created  :    30-Nov-2002
'Programmer    :    Joseph John

Option Explicit
Dim strerror As String
Private Declare Function InternetOpen Lib "wininet.dll" Alias "InternetOpenA" (ByVal lpszAgent As String, ByVal dwAccessType As Long, ByVal lpszProxyName As String, ByVal lpszProxyBypass As String, ByVal dwFlags As Long) As Long
Private Declare Function InternetOpenUrl Lib "wininet.dll" Alias "InternetOpenUrlA" (ByVal hInet As Long, ByVal lpszUrl As String, ByVal lpszHeaders As String, ByVal dwHeadersLength As Long, ByVal dwFlags As Long, ByVal dwContext As Long) As Long
Private Declare Function InternetCloseHandle Lib "wininet.dll" (ByVal hInet As Long) As Long
 
Private Const INTERNET_OPEN_TYPE_PRECONFIG = 0
Private Const INTERNET_FLAG_RELOAD = &H80000000
Private Const INTERNET_FLAG_KEEP_CONNECTION = &H400000
Private Const INTERNET_FLAG_NO_CACHE_WRITE = &H4000000
Private Function CheckConnectionPing() As Boolean
   Dim sTmp As String
   Dim hInet As Long
   Dim hUrl As Long
   Dim Flags As Long
   Dim url As Variant
   hInet = InternetOpen(App.Title, INTERNET_OPEN_TYPE_PRECONFIG, vbNullString, vbNullString, 0&)
   If hInet Then
      Flags = INTERNET_FLAG_KEEP_CONNECTION Or INTERNET_FLAG_NO_CACHE_WRITE Or INTERNET_FLAG_RELOAD
      hUrl = InternetOpenUrl(hInet, "http://mail.accelicim.com", vbNullString, 0, Flags, 0)
      If hUrl Then
         CheckConnectionPing = True
         Call InternetCloseHandle(hUrl)
      End If
   End If
   Call InternetCloseHandle(hInet)
End Function

Private Sub lstAdmin_DblClick()
Dim strsel As String
    strsel = lstAdmin.SelectedItem.Key
    Call doLoadForm(strsel)
End Sub

Private Sub lstBilling_DblClick()
Dim strsel As String
strsel = lstBilling.SelectedItem.Key
    
    Call doLoadForm(strsel)
End Sub

Private Sub lstCall_DblClick()
Dim strsel As String
    strsel = lstCall.SelectedItem.Key
    Call doLoadForm(strsel)
End Sub

Private Sub lstContract_DblClick()
Dim strsel As String
strsel = lstContract.SelectedItem.Key
    
    Call doLoadForm(strsel)
End Sub

Private Sub lstMaster_DblClick()
Dim strsel As String
strsel = lstMaster.SelectedItem.Key
    Call doLoadForm(strsel)
End Sub

Private Function doLoadForm(strKey As String)
Select Case strKey
Case "CN099"
       Call dofrmPosition(frmDeli, strKey)

Case "CN140"
       Call dofrmPosition(Missing_OE, strKey)
       Case "CN148"
            Call dofrmPosition(AmcConv, strKey)
       Case "MN100"
            'Call dofrmPosition(frmAreaManager, strKey)
       Case "MN101"
            Call dofrmPosition(frmCstArea, strKey)
       Case "MN102"
            Call dofrmPosition(frmCstDept, strKey)
       Case "MN103"
            Call dofrmPosition(frmCustomer, strKey)
       Case "MN107"
            Call dofrmPosition(frmCustomerRep, strKey)
       Case "MN108"
            Call dofrmPosition(frmTypeRep, strKey)
       Case "MN109"
            Call dofrmPosition(frmCustomerAreaRep, strKey)
       Case "MN110"
           ' Call dofrmPosition(frmEngineerRep, strKey)
            
       Case "CN100"
            Call dofrmPosition(frmInstall, strKey)
       Case "CN095"
            Call dofrmPosition(frmAMC, strKey)
       Case "CN103"
            Call dofrmPosition(frmPassive, strKey)
       Case "CN104"
            Call dofrmPosition(frmActive, strKey)
       'Case "CN105"
'            Call dofrmPosition(frmMappedInstall, strKey)
       Case "CN105"
           Call dofrmPosition(frmconver, strKey)
       Case "CN107"
            Call dofrmPosition(frmPendingInstall, strKey)
       Case "CN108"
            Call dofrmPosition(frmdespdetrep, strKey)
        Case "CN109"
             'Call docommiteddelvryrpt
            Call dofrmPosition(frmcommitedrpt, strKey)
       Case "CN110"
            Call dofrmPosition(frmCompltedInstall, strKey)
       Case "CN111"
            Call dofrmPosition(frmunderwarrep, strKey)
       Case "CN112"
            Call dofrmPosition(frmoutwarrep, strKey)
       Case "CN113"
            Call dofrmPosition(frmwarcanrep, strKey)
       Case "CN115"
            Call dofrmPosition(frmunderamcrep, strKey)
       Case "CN116"
           Call dofrmPosition(frmamcexprep, strKey)
       Case "CN119"
            Call dofrmPosition(frmamccanrep, strKey)
       Case "CN117"
            Call dofrmPosition(frmmachpoprep, strKey)
       Case "CN119"
          ' Call dofrmPosition(frmbillcolprjrep, strKey)
       Case "CN120"
            'Call dofrmPosition(frmnewbilldet, strKey)
       Case "CN121"
            'Call dofrmPosition(frmcustbillrpt, strKey)
       Case "CN122"
            'Call dofrmPosition(frmbillpendingrpt, strKey)
       Case "CN123"
            'Call dofrmPosition(frmcollprjrep, strKey)
       'newly Added
       Case "CN124"
            'Call dofrmPosition(frmolsrlocbill, strKey)
       Case "CN125"
           ' Call dofrmPosition(frmTypeRate, strKey)
       'Case "BL107"
        '    Call dofrmPosition(, strKey)
                   
       Case "CH100"
            'Call dofrmPosition(frmCallHandling, strKey)
       Case "CH102"
            'Call dofrmPosition(frmpendcallrpt, strKey)
       Case "CH103"
            'Call dofrmPosition(frmPendingCalls, strKey)
       Case "CH104"
            'Call dofrmPosition(frmUnAssignedCalls, strKey)
       Case "CH105"
           ' Call dofrmPosition(frmSparesPending, strKey)
       Case "CH106"
            'Call dofrmPosition(frmPartiallyClosed, strKey)
       Case "CH107"
            'Call dofrmPosition(frmClosed, strKey)
       Case "CH108"
            'Call dofrmPosition(frmCallsummary, strKey)
       Case "CH109"
           ' Call dofrmPosition(frmAnalysis, strKey)
       Case "CH110"
            'Call dofrmPosition(frmperfmeasurerep, strKey)
     
       Case "AD100"
           Call dofrmPosition(frmUserCreation, strKey)
       Case "AD101"
            Call dofrmPosition(frmafterdownload, strKey)
       Case "AD102"
            Call dofrmPosition(frmprocessb4upload, strKey)
       Case "AD103"
       If udtUserInfo.userId = "shekar" Or udtUserInfo.userId = "kp" Then
             Call dofrmPosition(frmMasterCustomer, strKey)
       End If
       Case "AD104"
            Call dofrmPosition(frmbackup, strKey)
       Case "AD106"
            Call dofrmPosition(frmHoCustomer, strKey)
                
       Case "BL100"
            'Call dofrmPosition(frmBillInvoice, strKey)
       Case "BL101"
           'Call dofrmPosition(frmPRA, strKey)
       Case "BL103"
            'Call dofrmPosition(frmPendInvoiceRep, strKey)
       Case "BL104"
            'Call dofrmPosition(frmCollectionRep, strKey)
       Case "BL105"
            'Call dofrmPosition(frmAmcOutstanding, strKey)
End Select
strMenusel = strKey
End Function


Private Sub MDIForm_Load()

Dim blnUser As Boolean
Dim retVar As Long
Dim hMenu As Long

    retVar = SetParent(frmToolTop.hwnd, mdifrmCSMS.hwnd)
    
'   Call doDbConnect
    Call doInitalize
    Call doInitializeTime
    
    frmToolTop.Show
    'frmToolTop.dtpClasp.Value = glblServerDate
    Call frmSearchCustomer.dofrmPosition(frmSearchCustomer, 70)
         
    hMenu = GetSystemMenu(hwnd, False)
    
    Call datecheck
    
    Call doLoadMasterMenu
    Call doLoadAmcMenu
    Call doLoadCHMenu
    Call doLoadAdminMenu
    Call doLoadBillMenu
    
''    udtUserInfo.userName = "Admin"
''    udtUserInfo.userAccLevel = "Admin"
    
    staCsms.Panels(2) = udtUserInfo.userName
    staCsms.Panels(3) = udtUserInfo.userId
    staCsms.Panels(4) = Format(glblServerDate, "ddd dd-MMM-yyyy")
    
    
End Sub

Private Function doLoadAdminMenu()
Dim adrsAdmin As New ADODB.Recordset

Dim lstItem As ListItem
Dim intWidth As Integer
Dim strsql As String

intWidth = Val(lstAdmin.ColumnHeaders(1).Width / 150)

strsql = " Select  menu_formcode, menu_subgroup, menu_formname FROM tblMenugen Where  " & _
         " menu_code ='ADMN' AND (menu_formcode<>'' OR menu_formcode Is Not Null) " & _
         " ORDER BY menu_formcode "
Call doSqlSelect(strsql, adrsAdmin)

lstAdmin.ListItems.Clear
'lstAdmin.Width = 3000
If adrsAdmin.RecordCount > 0 Then
   adrsAdmin.MoveFirst
   Do
        With lstAdmin
             If adrsAdmin("menu_formname") <> "" Then Set lstItem = .ListItems.Add(, adrsAdmin("menu_formcode"), adrsAdmin("menu_formname"))
             If adrsAdmin("menu_subgroup") = "F2" Then
                Set lstItem = .ListItems.Add(, , String(intWidth, "_"))
                lstItem.ForeColor = RGB(0, 130, 0)
                lstItem.Bold = True
             End If
        End With
        adrsAdmin.MoveNext
        
    Loop Until adrsAdmin.EOF = True
End If

Set lstItem = Nothing
Set adrsAdmin = Nothing
End Function


Private Function doLoadCHMenu()
Dim adrsCH As New ADODB.Recordset

Dim lstItem As ListItem
Dim intWidth As Integer
Dim strsql As String

intWidth = Val(lstCall.ColumnHeaders(1).Width / 150)

strsql = " Select  menu_formcode, menu_subgroup, menu_formname FROM tblMenugen Where  " & _
         " menu_code ='CALL' AND (menu_formcode<>'' OR menu_formcode Is Not Null) " & _
         " ORDER BY menu_formcode "
Call doSqlSelect(strsql, adrsCH)

lstCall.ListItems.Clear
'lstCall.Width = 3000
If adrsCH.RecordCount > 0 Then
   adrsCH.MoveFirst
   Do
        With lstCall
             If adrsCH("menu_formname") <> "" Then Set lstItem = .ListItems.Add(, adrsCH("menu_formcode"), adrsCH("menu_formname"))
             If adrsCH("menu_subgroup") = "F2" Then
                Set lstItem = .ListItems.Add(, , String(intWidth, "_"))
                lstItem.ForeColor = RGB(0, 130, 0)
                lstItem.Bold = True
             End If
        End With
        adrsCH.MoveNext
        
    Loop Until adrsCH.EOF = True
End If

Set lstItem = Nothing
Set adrsCH = Nothing
End Function

Private Function doLoadMasterMenu()
Dim adrsMaster As New ADODB.Recordset

Dim lstItem As ListItem
Dim intWidth As Integer
Dim strsql As String

intWidth = Val(lstMaster.ColumnHeaders(1).Width / 150)

strsql = " Select  menu_formcode, menu_subgroup, menu_formname FROM tblMenugen Where  " & _
         " menu_code ='MSTR' AND (menu_formcode<>'' OR menu_formcode Is Not Null) " & _
         " ORDER BY menu_formcode "
Call doSqlSelect(strsql, adrsMaster)

lstMaster.ListItems.Clear

If adrsMaster.RecordCount > 0 Then
   adrsMaster.MoveFirst
   Do
        With lstMaster
             If adrsMaster("menu_formname") <> "" Then Set lstItem = .ListItems.Add(, adrsMaster("menu_formcode"), adrsMaster("menu_formname"))
             If adrsMaster("menu_subgroup") = "F2" Then
                Set lstItem = .ListItems.Add(, , String(intWidth, "_"))
                lstItem.ForeColor = RGB(0, 130, 0)
                lstItem.Bold = True
             End If
        End With
        adrsMaster.MoveNext
        
    Loop Until adrsMaster.EOF = True
End If

Set lstItem = Nothing
Set adrsMaster = Nothing
End Function

Private Function doLoadAmcMenu()
Dim adrsContract As New ADODB.Recordset

Dim lstItem As ListItem
Dim intWidth As Integer
Dim strsql As String

intWidth = Val(lstContract.ColumnHeaders(1).Width / 150)

strsql = " Select  menu_formcode, menu_subgroup, menu_formname FROM tblMenugen Where  " & _
         " menu_code ='CONT' AND (menu_formcode<>'' OR menu_formcode Is Not Null) and menu_formcode not in ('CN121','CN122','CN123','CN126','CN127','CN128','CN129','CN130','CN131','CN132','CN133','CN114','CN165','CN190','CN097','CN098','CN155','CN134','CN135') " & _
         " ORDER BY menu_formcode "
Call doSqlSelect(strsql, adrsContract)

lstContract.ListItems.Clear

If adrsContract.RecordCount > 0 Then
   adrsContract.MoveFirst
   Do
        With lstContract
             If adrsContract("menu_formname") <> "" Then Set lstItem = .ListItems.Add(, adrsContract("menu_formcode"), adrsContract("menu_formname"))
             If adrsContract("menu_formcode") = "CN095" Then
             lstItem.Bold = True
             End If
             If adrsContract("menu_subgroup") = "F2" Then
                Set lstItem = .ListItems.Add(, , String(intWidth, "_"))
                lstItem.ForeColor = RGB(0, 130, 0)
                lstItem.Bold = True
             End If
        End With
        adrsContract.MoveNext
        
    Loop Until adrsContract.EOF = True
End If

Set lstItem = Nothing
Set adrsContract = Nothing
End Function


Private Function doLoadBillMenu()
Dim adrsContract As New ADODB.Recordset

Dim lstItem As ListItem
Dim intWidth As Integer
Dim strsql As String

intWidth = Val(lstBilling.ColumnHeaders(1).Width / 150)

strsql = " Select  menu_formcode, menu_subgroup, menu_formname FROM tblMenugen Where  " & _
         " menu_code ='BILL' AND (menu_formcode<>'' OR menu_formcode Is Not Null) " & _
         " ORDER BY menu_formcode "
Call doSqlSelect(strsql, adrsContract)

lstBilling.ListItems.Clear

If adrsContract.RecordCount > 0 Then
   adrsContract.MoveFirst
   Do
        With lstBilling
             If adrsContract("menu_formname") <> "" Then Set lstItem = .ListItems.Add(, adrsContract("menu_formcode"), adrsContract("menu_formname"))
             If adrsContract("menu_subgroup") = "F2" Then
                Set lstItem = .ListItems.Add(, , String(intWidth, "_"))
                lstItem.ForeColor = RGB(0, 130, 0)
                lstItem.Bold = True
             End If
        End With
        adrsContract.MoveNext
    Loop Until adrsContract.EOF = True
End If

Set lstItem = Nothing
Set adrsContract = Nothing
End Function

Private Sub MDIForm_Unload(Cancel As Integer)
    End
End Sub

Private Sub SMTP1_ErrorSMTP(ByVal Number As Integer, Description As String)
'MsgBox Description
strerror = "Y"
End Sub

Private Sub Timer1_Timer()
If frmToolTop.lblCaption.ForeColor = &H80& Then
    frmToolTop.lblCaption.ForeColor = vbBlue
Else
    frmToolTop.lblCaption.ForeColor = &H80&
End If
Call domsgclear
End Sub

Private Sub Timer2_Timer()
    Call doInitializeTime
End Sub

Sub datecheck()
'Escallation Program
'Developed by :BHUVANESHWARAN.V
'Start Date :03/jan/2003
Dim adrsdtchk As New ADODB.Recordset
Call doSqlSelect("select d_mdate from Tbl_Source", adrsdtchk)
If adrsdtchk.RecordCount > 0 And (adrsdtchk!d_mdate < glblServerDate) Then
    If CheckConnectionPing = True Then
        makepend
        callpend
        If Not strerror = "Y" Then
            doSqlUpdate ("update tbl_source set t_new_update_Path ='CSMSC0NVERSI0N'")
            doSqlUpdate ("update Tbl_Source set d_mdate=" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & "")
        End If
    End If
End If
End Sub

Sub callpend()
Dim strmail As String
Dim ADRSMIS As New ADODB.Recordset
Dim strMessage As String
   Call doSqlSelect("select T_Mailid from Tbl_MIS_Master", ADRSMIS)
   If ADRSMIS.RecordCount > 0 Then
        ADRSMIS.MoveFirst
        SMTP1.Server = udtsourceInfo.strserverip
        SMTP1.MailFrom = udtsourceInfo.strsendermail
        SMTP1.MessageSubject = "CSMS Escalation Report As on " + Format(glblServerDate, glblDateFormat)
        SMTP1.MessageText = "PSA:CSMS Escalation Report "
        SMTP1.Attachments.Add App.Path & "\pendlist.txt"
        strmail = ""
        'ADRSMIS.MoveNext
        Do While Not ADRSMIS.EOF
            If Not strerror = "Y" Then
                SMTP1.SendTo = Trim(ADRSMIS!T_MailID)
                SMTP1.SendEmail
            Else
                Exit Do
            End If
            ADRSMIS.MoveNext
        Loop
   End If
End Sub

Private Function sp_adj(dis_text As Variant, dis_num As Integer)
Dim cus_name, len_cus, bal_cus
'If Not IsNull(dis_text) Then
If Len(Trim(dis_text)) <> 0 Then
    cus_name = Trim(Mid(Trim(dis_text), 1, dis_num - 3))
    len_cus = Len(cus_name)
    bal_cus = dis_num - len_cus
    sp_adj = cus_name & Space(bal_cus)
Else
    sp_adj = Space(dis_num)
End If
End Function

Sub makepend()
Dim strcallstat As String
Dim i, j
Dim st, ar, NEW_CUS
Dim a(8), b(8), bc(8), bd(8), be(8), bf(8), bg(8), bh(8), d(3), e(3)
Dim f7(3), f4(3), f1(3), fr(3), ff(3)
Dim dt, no7, no4, no1, c, cr, cf, cdt, sd, wd, wdn
Dim adrs As New ADODB.Recordset
For j = 1 To 8
    If j = 8 Then cdt = 30 Else cdt = j
    Call doSqlSelect("SELECT count(*) AS num From Tbl_CallHeader WHERE datediff('d',D_RegDate,now()) >= " & cdt & " and (T_CallStatus='Pending' or  t_callstatus='Partially Closed') AND T_cancelflag='A'", adrs)
    a(j) = adrs!num
    Call doSqlSelect("SELECT count(*) AS num From Tbl_CallHeader WHERE datediff('d',D_RegDate,now()) >= " & cdt & " And T_cancelflag='A' And B_EngAlloted=0", adrs)
    b(j) = adrs!num
    Call doSqlSelect("SELECT COUNT(*) AS NUM FROM Tbl_CallHeader A, Tbl_CallDetails B WHERE A.N_Visits = B.N_AttendedSno AND A.n_recordid=b.headerrec_id AND a.T_CallStatus = 'Pending' And a.T_cancelflag = 'A' And b.T_PendingReason = 'Pending For Spares' AND datediff('d',a.D_RegDate,now()) >= " & cdt, adrs)
    bc(j) = adrs!num
    Call doSqlSelect("SELECT COUNT(*) AS NUM FROM Tbl_CallHeader A, Tbl_CallDetails B WHERE A.N_Visits = B.N_AttendedSno AND A.n_recordid=b.headerrec_id AND a.T_CallStatus = 'Partially Closed' And a.T_cancelflag = 'A' AND datediff('d',a.D_RegDate,now()) >= " & cdt, adrs)
    bd(j) = adrs!num
    Call doSqlSelect("SELECT COUNT(*) AS NUM FROM Tbl_CallHeader A, Tbl_CallDetails B WHERE A.N_Visits = B.N_AttendedSno AND A.n_recordid=b.headerrec_id AND a.T_CallStatus = 'Pending' And b.t_pendingreason='Pending For Others' and a.T_cancelflag = 'A' AND datediff('d',a.D_RegDate,now()) >= " & cdt, adrs)
    be(j) = adrs!num
    Call doSqlSelect("SELECT COUNT(*) AS NUM FROM Tbl_CallHeader A, Tbl_CallDetails B WHERE A.N_Visits = B.N_AttendedSno AND A.n_recordid=b.headerrec_id AND a.T_CallStatus = 'Pending' And b.t_pendingreason='Pending For Assistance' and a.T_cancelflag = 'A' AND datediff('d',a.D_RegDate,now()) >= " & cdt, adrs)
    bf(j) = adrs!num
    Call doSqlSelect("SELECT COUNT(*) AS NUM FROM Tbl_CallHeader A, Tbl_CallDetails B WHERE A.N_Visits = B.N_AttendedSno AND A.n_recordid=b.headerrec_id AND a.T_CallStatus = 'Pending' And b.t_pendingreason='Customer Not Available' and a.T_cancelflag = 'A' AND datediff('d',a.D_RegDate,now()) >= " & cdt, adrs)
    bg(j) = adrs!num
    Call doSqlSelect("SELECT COUNT(*) AS NUM FROM Tbl_CallHeader A WHERE A.N_Visits =0 AND a.b_engalloted=1 AND a.T_CallStatus = 'Pending' and a.T_cancelflag = 'A' AND datediff('d',a.D_RegDate,now()) >= " & cdt, adrs)
    bh(j) = adrs!num

Next j
Open App.Path & "\pendlist.txt" For Output As #1 ' Open file for output.
Write #1, Space(160)
Write #1, Space(160)
Write #1, "                             CSMS ESCALATION REPORT                                                                                                            "
Write #1, "                             -----------------------                                                                                                            "
Write #1, "   AREA :" & sp_adj(udtsourceInfo.strAreaName, 20) & Space(139)
Write #1, "   DATE :" & Format(glblServerDate, glblDateFormat) & Space(148)
Write #1, "   TIME :" & Format(glblServerTime, glblTimeFormat) & Space(148)
Write #1, Space(163)
Write #1, Space(162)
Write #1, Space(162)
Write #1, Space(163)
Call doSqlSelect("SELECT count(*) AS num From Tbl_Engineer WHERE T_sourceid= '" & Trim(udtsourceInfo.strSourceID) & "' And T_isonjob='A' and T_Eng_Type ='RES'", adrs)
cr = adrs!num
Call doSqlSelect("SELECT count(*) AS num From Tbl_Engineer WHERE T_sourceid= '" & Trim(udtsourceInfo.strSourceID) & "' And T_isonjob='A'and T_Eng_Type ='FLD'", adrs)
cf = adrs!num
c = cr + cf
Write #1, "                         PENDING CALL ANALYSIS  " & Space(113)
Write #1, "---------------------------------------------------------------------------------------------" & Space(70)
Write #1, "                         >=1    >=2    >=3    >=4    >=5    >=6    >=7    >=30               " & Space(70)
Write #1, "                         Days   Days   Days   Days   Days   Days   Days   Days               " & Space(70)
Write #1, "---------------------------------------------------------------------------------------------" & Space(70)
Write #1, "   ALL                    " & sp_adj(a(1), 7) & sp_adj(a(2), 7) & sp_adj(a(3), 7) & sp_adj(a(4), 7) & sp_adj(a(5), 7) & sp_adj(a(6), 7) & sp_adj(a(7), 7) & sp_adj(a(8), 7) & Space(81)
Write #1, "---------------------------------------------------------------------------------------------" & Space(70)
Write #1, "   UNASSIGNED CALLS          " & sp_adj(b(1), 7) & sp_adj(b(2), 7) & sp_adj(b(3), 7) & sp_adj(b(4), 7) & sp_adj(b(5), 7) & sp_adj(b(6), 7) & sp_adj(b(7), 7) & sp_adj(b(8), 7) & Space(81)
Write #1, "   NOT RESPONDED CALLS       " & sp_adj(bh(1), 7) & sp_adj(bh(2), 7) & sp_adj(bh(3), 7) & sp_adj(bh(4), 7) & sp_adj(bh(5), 7) & sp_adj(bh(6), 7) & sp_adj(bh(7), 7) & sp_adj(bh(8), 7) & Space(81)
Write #1, "   PENDING DUE TO SPARES     " & sp_adj(bc(1), 7) & sp_adj(bc(2), 7) & sp_adj(bc(3), 7) & sp_adj(bc(4), 7) & sp_adj(bc(5), 7) & sp_adj(bc(6), 7) & sp_adj(bc(7), 7) & sp_adj(bc(8), 7) & Space(81)
Write #1, "   PENDING DUE TO OTHERS     " & sp_adj(be(1), 7) & sp_adj(be(2), 7) & sp_adj(be(3), 7) & sp_adj(be(4), 7) & sp_adj(be(5), 7) & sp_adj(be(6), 7) & sp_adj(be(7), 7) & sp_adj(be(8), 7) & Space(81)
Write #1, "   PENDING DUE TO ASSISTANCE " & sp_adj(bf(1), 7) & sp_adj(bf(2), 7) & sp_adj(bf(3), 7) & sp_adj(bf(4), 7) & sp_adj(bf(5), 7) & sp_adj(bf(6), 7) & sp_adj(bf(7), 7) & sp_adj(bf(8), 7) & Space(81)
Write #1, "   CUSTOMER NOT AVAILABLE    " & sp_adj(bg(1), 7) & sp_adj(bg(2), 7) & sp_adj(bg(3), 7) & sp_adj(bg(4), 7) & sp_adj(bg(5), 7) & sp_adj(bg(6), 7) & sp_adj(bg(7), 7) & sp_adj(bg(8), 7) & Space(81)
Write #1, "   PARTIALY CLOSED           " & sp_adj(bd(1), 7) & sp_adj(bd(2), 7) & sp_adj(bd(3), 7) & sp_adj(bd(4), 7) & sp_adj(bd(5), 7) & sp_adj(bd(6), 7) & sp_adj(bd(7), 7) & sp_adj(bd(8), 7) & Space(81)
Write #1, "---------------------------------------------------------------------------------------------" & Space(70)
Write #1, Space(163)
Write #1, Space(163)
Write #1, Space(163)
Write #1, Space(163)
Write #1, "                         CALL COMPLETION  ANALYSIS  - LAST 3 DAYS                            " & Space(70)
Write #1, "---------------------------------------------------------------------------------------------" & Space(70)
Write #1, "   Total Enginers :" & c & " (Field : " & cf & "   Residentail : " & cr & ")                 " & Space(94)
Write #1, "---------------------------------------------------------------------------------------------" & Space(70)
Write #1, "   DATE                  Registered                   Completed      *Zero Call Completed    " & Space(70)
Write #1, "                              calls                       calls      (Field Eng.) (Res.Eng.) " & Space(70)
Write #1, "---------------------------------------------------------------------------------------------" & Space(70)
dt = Date - 1
For j = 1 To 3
    Call doSqlSelect("SELECT COUNT(*) AS NUM From Tbl_CallHeader WHERE D_RegDate= " & glblDateConnect & dt & glblDateConnect & " And T_cancelflag='A'", adrs)
    d(j) = adrs!num
    Call doSqlSelect("SELECT Count(*) AS NUM From Tbl_CallHeader WHERE T_cancelflag='A' AND D_CompletedDate= " & glblDateConnect & dt & glblDateConnect & "", adrs)
    e(j) = adrs!num
    Call doSqlSelect("SELECT count(*) AS num From Tbl_Engineer WHERE T_Eng_Type = 'FLD' and  T_sourceid = '" & Trim(udtsourceInfo.strSourceID) & "' and T_isonjob = 'A' and T_EngineerCode in (SELECT [Tbl_CallDetails].[T_AttdEngCode]From Tbl_CallHeader, Tbl_CallDetails WHERE [Tbl_CallHeader].[T_RegNo]=[Tbl_CallDetails].[T_Regno] And [Tbl_CallHeader].[T_CallStatus]='Completed' And [Tbl_CallHeader].[T_cancelflag]='A' And [Tbl_CallHeader].[D_CompletedDate]= " & glblDateConnect & dt & glblDateConnect & " And tbl_calldetails.n_attendedsno=tbl_callheader.n_visits)", adrs)
    ff(j) = cf - adrs!num
    Call doSqlSelect("SELECT count(*) AS num From Tbl_Engineer WHERE T_Eng_Type = 'RES' and  T_sourceid = '" & Trim(udtsourceInfo.strSourceID) & "' and T_isonjob = 'A' and T_EngineerCode in (SELECT [Tbl_CallDetails].[T_AttdEngCode]From Tbl_CallHeader, Tbl_CallDetails WHERE [Tbl_CallHeader].[T_RegNo]=[Tbl_CallDetails].[T_Regno] And [Tbl_CallHeader].[T_CallStatus]='Completed' And [Tbl_CallHeader].[T_cancelflag]='A' And [Tbl_CallHeader].[D_CompletedDate]= " & glblDateConnect & dt & glblDateConnect & " And tbl_calldetails.n_attendedsno=n_visits)", adrs)
    fr(j) = cr - adrs!num
    wd = DatePart("w", dt)
    wdn = WeekdayName(wd)
    Write #1, "   " & Format(DateValue(dt), glblDateFormat) & "  " & Mid(wdn, 1, 3) & "              " & sp_adj(d(j), 29) & sp_adj(e(j), 15) & sp_adj(ff(j), 13) & sp_adj(fr(j), 7) & Space(67)
    dt = dt - 1
Next j
Write #1, "---------------------------------------------------------------------------------------------" & Space(70)
Write #1, "  *based on call completed engineers(not Allotted engineers)                                 " & Space(70)
Write #1, Space(163)
Write #1, Space(163)
Write #1, Space(163)
Write #1, Space(163)
Call doSqlSelect("SELECT tbl_callheader.t_regno , tbl_callheader.t_custname, tbl_callheader.t_problemreported , tbl_callheader.d_regdate , tbl_callheader.dt_regtime , tbl_engineer.T_Engineername , tbl_callheader.n_visits,datediff('d',tbl_callheader.d_regdate,date()) as cmi,tbl_callheader.t_callstatus as t_callstatus FROM tbl_callheader LEFT JOIN tbl_engineer ON tbl_callheader.t_engineercode = tbl_engineer.t_engineercode WHERE (tbl_callheader.t_callstatus='Pending' or tbl_callheader.t_callstatus='Partially Closed') and  tbl_callheader.T_cancelflag='A'  and datediff('d',tbl_callheader.D_RegDate,now()) >= 2 order by tbl_callheader.t_callstatus,tbl_callheader.d_regdate", adrs)
i = adrs.RecordCount
Write #1, "                                  PENDING CALLS >= 2 DAYS                                    " & Space(70)
Write #1, " Total Pending Calls > =2 Days : " + str(i)
Write #1, "-----------------------------------------------------------------------------------------------------------------------------------------------------------------"
Write #1, " Reg.Date/Time      Reg.No.          Customer                        NDP     Problem Reported                 Engineer                 CallStatus      VISIT     "
Write #1, "-----------------------------------------------------------------------------------------------------------------------------------------------------------------"
If adrs.RecordCount > 0 Then
    Call doSqlSelect("SELECT tbl_callheader.t_regno , tbl_callheader.t_custname, tbl_callheader.t_problemreported , tbl_callheader.d_regdate , tbl_callheader.dt_regtime , tbl_engineer.T_Engineername , tbl_callheader.n_visits,datediff('d',tbl_callheader.d_regdate,date()) as cmi,tbl_callheader.t_callstatus as t_callstatus FROM tbl_callheader LEFT JOIN tbl_engineer ON tbl_callheader.t_engineercode = tbl_engineer.t_engineercode WHERE (tbl_callheader.t_callstatus='Pending' or tbl_callheader.t_callstatus='Partially Closed') and  tbl_callheader.T_cancelflag='A'  and datediff('d',tbl_callheader.D_RegDate,now()) >= 2 order by tbl_callheader.t_callstatus,tbl_callheader.d_regdate", adrs)
    'Write #1, "Call Status :Pending                                                                                                                                           |"
    For j = 1 To i
        st = "   " & Format(DateValue(adrs(3)), "dd-MM-yy") & " " & Format((adrs(4)), "hh:mm AMPM") & "   " & sp_adj(adrs(0), 14) & sp_adj(adrs(1), 35) & sp_adj(adrs(7), 8) & sp_adj(adrs(2), 33) & sp_adj(adrs(5), 23) & sp_adj(adrs!t_callstatus, 19) & sp_adj(adrs(6), 5) & "       "
        'st = "|  " & Format(DateValue(adrs(3)), 'dd-MM-yy') & " " & Format((adrs(4)), "hh:mm AMPM") & "   " & sp_adj(adrs(0), 14) & sp_adj(adrs(1), 35) & sp_adj(adrs(7), 8) & sp_adj(adrs(2), 40) & sp_adj(adrs(5), 28) & sp_adj(adrs(6), 5) & "|"
        Write #1, Trim(st)
        adrs.MoveNext
    Next j
End If
Write #1, "**NDP-No.of Days Pending"
Close #1
Set adrs = Nothing
End Sub
Private Function docommiteddelvryrpt()
Dim adrscommited As New ADODB.Recordset
Dim xlapp As Excel.Application
Dim xlsheet As Excel.Worksheet
Dim xlbook As Excel.Workbook
Dim strsql As String
Dim strcompinstallsql1 As String
Dim intirow As Integer
Dim intitemp As Integer
Dim stricno As String
mdifrmCSMS.MousePointer = vbHourglass
strsql = "SELECT a.t_custname, a.T_OENO, a.T_BrOENo, a.T_OriginatingAName, a.T_SupportingANAme, b.T_ConfigDetails, a.commiteddate,b.T_DespatchedDt " & _
           " FROM tbl_installation AS a, tbl_installation_oldconfiguration AS b " & _
           " WHERE a.n_recordid=b.n_recordid and a.t_status = 'P' and a.commiteddate <  date() "
           
           Call doSqlSelect(strsql, adrscommited)
          
       If adrscommited.RecordCount > 0 Then
   
          intirow = 7
            Set xlapp = CreateObject("Excel.Application")
            Set xlbook = xlapp.Workbooks.Add
            Set xlsheet = xlapp.Sheets(1)
            xlsheet.PageSetup.LeftMargin = 0.35
            xlsheet.PageSetup.RightMargin = 0.2
            xlsheet.PageSetup.PaperSize = xlPaperA4
            xlsheet.PageSetup.Zoom = 85
            xlsheet.Cells(2, 9) = udtsourceInfo.strAreaName
            xlsheet.Cells(3, 9) = "'" + str(glblServerDate)
            xlsheet.Range("A2:AB2").Select
            With xlsheet.Range("A2:AB2").Font
                    .Name = "Verdana"
                    .FontStyle = "bold"
                    '.Color = RGB(0, 255, 255)
                    .Size = 8
            End With
            xlsheet.Range("A3:AB3").Select
            With xlsheet.Range("A3:AB3").Font
                    .Name = "Verdana"
                    .FontStyle = "bold"
                    '.Color = RGB(0, 255, 255)
                    .Size = 8
            End With
            xlsheet.Cells(4, 6) = "Committed Delivery Report"
            xlsheet.Range("A4:AB4").Select
            With xlsheet.Range("A4:AB4").Font
                    .Name = "Verdana"
                    .FontStyle = "bold"
       '             .Color = RGB(0, 255, 255)
                    .Size = 10
            End With
       
            With xlsheet.Range("A6:AB6").Interior
                    .Color = RGB(250, 200, 150)
                    '.Pattern = xlPatternHorizontal
                    .PatternColor = RGB(250, 200, 150)
                    '.FontStyle = "bold"
            End With
            'xlsheet.Cells(5, 9) = "Total Qty :" + Str(Totcount)
            With xlsheet.Range("I5:I5").Font
                    .Name = "Verdana"
                    .FontStyle = "bold"
       '             .Color = RGB(0, 255, 255)
                    .Size = 8
            End With
            intirow = intirow + 1
            xlsheet.Cells(6, 2) = "HoOeno"
'            With xlsheet.Range("A6:AB6").Font
'                    .Name = "Verdana"
'                    .FontStyle = "bold"
'       '             .Color = RGB(0, 255, 255)
'                    .Size = 10
'            End With
            xlsheet.Cells(6, 3).ColumnWidth = 25
            xlsheet.Cells(6, 3) = "Customer"
            xlsheet.Cells(6, 4).ColumnWidth = 15
            xlsheet.Cells(6, 4) = "Br.OENo"
             xlsheet.Cells(6, 5).ColumnWidth = 15
            xlsheet.Cells(6, 5) = "Originating Area"
             xlsheet.Cells(6, 6).ColumnWidth = 25
            xlsheet.Cells(6, 6) = "Supporting Area"
            xlsheet.Cells(6, 7).ColumnWidth = 35
            xlsheet.Cells(6, 7) = "Config Details"
             xlsheet.Cells(6, 8).ColumnWidth = 15
            xlsheet.Cells(6, 8) = "Committed Date"
            xlsheet.Cells(6, 9).ColumnWidth = 15
            xlsheet.Cells(6, 9) = "Despatched Date"
              adrscommited.MoveFirst
              Do While Not adrscommited.EOF
              xlsheet.Cells(intirow, 2) = adrscommited!T_OENO
           
              xlsheet.Cells(intirow, 3) = adrscommited!t_custname
              xlsheet.Cells(intirow, 4) = adrscommited!T_BrOENo
              xlsheet.Cells(intirow, 5) = adrscommited!T_originatinganame
              xlsheet.Cells(intirow, 6) = adrscommited!T_supportinganame
              xlsheet.Cells(intirow, 7) = adrscommited!T_ConfigDetails
              xlsheet.Cells(intirow, 8) = Trim(Format(adrscommited!commiteddate, glblDateFormat))
             xlsheet.Cells(intirow, 8) = Trim(Format(adrscommited!T_DespatchedDt, glblDateFormat))

              adrscommited.MoveNext
              intirow = intirow + 1
              Loop
              
             xlapp.Application.Visible = True
            mdifrmCSMS.MousePointer = vbDefault
      Else
            mdifrmCSMS.MousePointer = vbDefault
            Call doMsgDisplay("ASSL2007")
           
   End If
   Set adrscommited = Nothing
End Function

