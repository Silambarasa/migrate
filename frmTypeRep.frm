VERSION 5.00
Begin VB.Form frmTypeRep 
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   7050
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   11505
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
   ScaleHeight     =   7050
   ScaleWidth      =   11505
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraManager 
      BorderStyle     =   0  'None
      Height          =   6735
      Left            =   0
      TabIndex        =   0
      Top             =   360
      Width           =   11535
      Begin VB.TextBox txtMcModel 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3960
         MaxLength       =   50
         TabIndex        =   6
         Tag             =   "Customer Name"
         ToolTipText     =   "Maximum Length 50"
         Top             =   3360
         Width           =   2880
      End
      Begin VB.TextBox txtMake 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3960
         MaxLength       =   50
         TabIndex        =   5
         Tag             =   "Customer Name"
         ToolTipText     =   "Maximum Length 50"
         Top             =   3000
         Width           =   2880
      End
      Begin VB.TextBox txtMCType 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3960
         MaxLength       =   50
         TabIndex        =   4
         Tag             =   "Customer Name"
         ToolTipText     =   "Maximum Length 50"
         Top             =   2640
         Width           =   2880
      End
      Begin VB.CommandButton cmdOk 
         Caption         =   "Ok"
         Height          =   315
         Left            =   5040
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   3720
         Width           =   975
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   315
         Left            =   6120
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   3720
         Width           =   975
      End
      Begin VB.Image imgHelpMcModel 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   6825
         Stretch         =   -1  'True
         Top             =   3360
         Width           =   255
      End
      Begin VB.Label lblCaptionCustomer 
         AutoSize        =   -1  'True
         Caption         =   "M/C Model"
         ForeColor       =   &H80000007&
         Height          =   195
         Index           =   6
         Left            =   2280
         TabIndex        =   9
         Top             =   3405
         Width           =   900
      End
      Begin VB.Image imgHelpMake 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   6825
         Stretch         =   -1  'True
         Top             =   3000
         Width           =   255
      End
      Begin VB.Label lblCaptionCustomer 
         AutoSize        =   -1  'True
         Caption         =   "Make"
         ForeColor       =   &H80000007&
         Height          =   195
         Index           =   5
         Left            =   2280
         TabIndex        =   8
         Top             =   3045
         Width           =   450
      End
      Begin VB.Image imgHelpType 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   6825
         Stretch         =   -1  'True
         Top             =   2640
         Width           =   255
      End
      Begin VB.Label lblCaptionCustomer 
         AutoSize        =   -1  'True
         Caption         =   "M/C Type"
         ForeColor       =   &H80000007&
         Height          =   195
         Index           =   4
         Left            =   2280
         TabIndex        =   7
         Top             =   2685
         Width           =   825
      End
      Begin VB.Shape Shape3 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   1695
         Left            =   2160
         Top             =   2520
         Width           =   5175
      End
   End
   Begin VB.Label lblFormHeading 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "MAKE / MODEL WISE REPORT"
      ForeColor       =   &H00000080&
      Height          =   285
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   11595
   End
End
Attribute VB_Name = "frmTypeRep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCancel_Click()
Unload Me
End Sub

Private Sub Form_Load()
    Call doFormSettings(Me)
End Sub
