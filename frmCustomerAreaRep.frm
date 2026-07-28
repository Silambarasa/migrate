VERSION 5.00
Begin VB.Form frmCustomerAreaRep 
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   6525
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   10530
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
   ScaleHeight     =   6525
   ScaleWidth      =   10530
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraManager 
      BorderStyle     =   0  'None
      Height          =   1695
      Left            =   1800
      TabIndex        =   0
      Top             =   2520
      Width           =   4815
      Begin VB.CommandButton cmdOk 
         Caption         =   "Ok"
         Height          =   315
         Left            =   2520
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   1080
         Width           =   975
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   315
         Left            =   3600
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   1080
         Width           =   975
      End
      Begin VB.OptionButton optNatCustomer 
         Caption         =   "Customer Area List"
         Height          =   255
         Left            =   240
         TabIndex        =   2
         Top             =   240
         Value           =   -1  'True
         Width           =   2415
      End
      Begin VB.OptionButton optLocCustomer 
         Caption         =   "Area Manager List"
         Height          =   255
         Left            =   240
         TabIndex        =   1
         Top             =   600
         Width           =   2415
      End
      Begin VB.Shape Shape3 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   1455
         Left            =   120
         Top             =   120
         Width           =   4575
      End
   End
   Begin VB.Label lblFormHeading 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "CUSTOMER AREA / AREA MANAGER WISE REPORT"
      ForeColor       =   &H00000080&
      Height          =   285
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   8355
   End
End
Attribute VB_Name = "frmCustomerAreaRep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCancel_Click()
Unload Me
End Sub
