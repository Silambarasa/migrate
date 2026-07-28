VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmCstGroup 
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   7110
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   10830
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
   ScaleHeight     =   7110
   ScaleWidth      =   10830
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraCustomerGrp 
      BorderStyle     =   0  'None
      Height          =   2055
      Left            =   240
      TabIndex        =   9
      Top             =   2400
      Visible         =   0   'False
      Width           =   6255
      Begin VB.TextBox txtCode 
         Height          =   285
         Left            =   2160
         MaxLength       =   30
         TabIndex        =   13
         Tag             =   "Country Name"
         Top             =   600
         Width           =   495
      End
      Begin VB.CommandButton cmdOk 
         Caption         =   "Ok"
         Height          =   315
         Left            =   3840
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   1440
         Width           =   975
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   315
         Left            =   4920
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   1440
         Width           =   975
      End
      Begin VB.TextBox txtCstGrp 
         Height          =   285
         Left            =   2160
         MaxLength       =   30
         TabIndex        =   10
         Tag             =   "State name"
         Top             =   960
         Width           =   3255
      End
      Begin VB.Shape Shape3 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   1815
         Left            =   120
         Top             =   120
         Width           =   6015
      End
      Begin VB.Label lblCode 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Code"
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
         Left            =   360
         TabIndex        =   19
         Top             =   615
         Width           =   495
      End
      Begin VB.Label lblTitleCity 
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
         TabIndex        =   18
         Top             =   240
         Width           =   855
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   3
         Left            =   360
         TabIndex        =   17
         Top             =   1500
         Width           =   105
      End
      Begin VB.Label lblReq 
         AutoSize        =   -1  'True
         Caption         =   "Required"
         Height          =   195
         Index           =   3
         Left            =   480
         TabIndex        =   16
         Top             =   1500
         Width           =   765
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   1920
         TabIndex        =   15
         Top             =   960
         Width           =   105
      End
      Begin VB.Label lblCstGrp 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Customer Dept."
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
         Left            =   360
         TabIndex        =   14
         Top             =   975
         Width           =   1545
      End
   End
   Begin VB.Frame fraPanel 
      BorderStyle     =   0  'None
      Height          =   6855
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7215
      Begin VB.CommandButton cmdAction 
         Caption         =   "View"
         Height          =   255
         Index           =   3
         Left            =   3627
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   360
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Close"
         Height          =   255
         Index           =   5
         Left            =   6045
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   360
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Print"
         Height          =   255
         Index           =   4
         Left            =   4836
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   360
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Delete"
         Height          =   255
         Index           =   2
         Left            =   2418
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   360
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Modify"
         Height          =   255
         Index           =   1
         Left            =   1209
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   360
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Insert"
         Height          =   255
         Index           =   0
         Left            =   0
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   360
         Width           =   1000
      End
      Begin MSComctlLib.ListView lvwCstGroup 
         Height          =   6135
         Left            =   0
         TabIndex        =   7
         Top             =   720
         Width           =   7095
         _ExtentX        =   12515
         _ExtentY        =   10821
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
         NumItems        =   3
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Text            =   "Sr.No"
            Object.Width           =   1764
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "Code"
            Object.Width           =   1764
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "Customer Department"
            Object.Width           =   7937
         EndProperty
      End
      Begin VB.Label lblFormHeading 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "CUSTOMER DEPARTMENT MASTER"
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   0
         TabIndex        =   8
         Top             =   0
         Width           =   7155
      End
   End
End
Attribute VB_Name = "frmCstGroup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strMode As String

Private Sub cmdAction_Click(Index As Integer)
    Select Case Index
           Case 0
                fraCustomerGrp.Visible = True
           Case 1
                fraCustomerGrp.Visible = True
           Case 2
                fraCustomerGrp.Visible = True
           Case 3
                fraCustomerGrp.Visible = True
           Case 4
                fraCustomerGrp.Visible = True
           Case 5
                Unload Me
                Exit Sub
     End Select
     
Call doLockfrm(Me)
fraCustomerGrp.Enabled = True
End Sub

Private Sub cmdCancel_Click()
    fraCustomerGrp.Visible = False
    Call doUnlockfrm(frmCstGroup)
End Sub

Private Sub cmdOk_Click()
    fraCustomerGrp.Visible = False
    Call doUnlockfrm(frmCstGroup)
End Sub

Private Sub Form_Load()
    Call doFormSettings(Me)
End Sub


