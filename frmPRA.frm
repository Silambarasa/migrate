VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmPRA 
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   6870
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   11865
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
   ScaleHeight     =   6870
   ScaleWidth      =   11865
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
      Height          =   7140
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12255
      Begin VB.CommandButton cmdCancel 
         Appearance      =   0  'Flat
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   300
         Left            =   10560
         Style           =   1  'Graphical
         TabIndex        =   23
         Top             =   6360
         Width           =   1000
      End
      Begin VB.CommandButton cmdOk 
         Caption         =   "Ok"
         Height          =   300
         Left            =   9480
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   6360
         Width           =   1000
      End
      Begin TabDlg.SSTab SSTPRA 
         Height          =   5775
         Left            =   240
         TabIndex        =   24
         Top             =   480
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   10186
         _Version        =   393216
         Tab             =   1
         TabHeight       =   520
         BackColor       =   12632256
         ForeColor       =   128
         TabCaption(0)   =   "Customer Details"
         TabPicture(0)   =   "frmPRA.frx":0000
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "txtRemarks"
         Tab(0).Control(1)=   "txtPRANo"
         Tab(0).Control(2)=   "txtBankName"
         Tab(0).Control(3)=   "txtChequeNo"
         Tab(0).Control(4)=   "optCheque"
         Tab(0).Control(5)=   "optCash"
         Tab(0).Control(6)=   "txtdept"
         Tab(0).Control(7)=   "txtarea"
         Tab(0).Control(8)=   "txtCustomerName"
         Tab(0).Control(9)=   "txtsearch"
         Tab(0).Control(10)=   "txtPraAmount"
         Tab(0).Control(11)=   "dtpInvDt"
         Tab(0).Control(12)=   "lstCustomer"
         Tab(0).Control(13)=   "dtpChequeDt"
         Tab(0).Control(14)=   "lblCaptionCustomer(0)"
         Tab(0).Control(15)=   "lblCaptionCustomer(4)"
         Tab(0).Control(16)=   "lblCaptionCustomer(3)"
         Tab(0).Control(17)=   "lblCaptionCustomer(2)"
         Tab(0).Control(18)=   "Shape2"
         Tab(0).Control(19)=   "Label6"
         Tab(0).Control(20)=   "lblArea"
         Tab(0).Control(21)=   "lblDept"
         Tab(0).Control(22)=   "lblCustName"
         Tab(0).Control(23)=   "imgHelpCust"
         Tab(0).Control(24)=   "Label1"
         Tab(0).Control(25)=   "lblCaptionCustomer(6)"
         Tab(0).Control(26)=   "lblCaptionCustomer(7)"
         Tab(0).ControlCount=   27
         TabCaption(1)   =   "PRA Details"
         TabPicture(1)   =   "frmPRA.frx":001C
         Tab(1).ControlEnabled=   -1  'True
         Tab(1).Control(0)=   "lblReq(1)"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).Control(1)=   "Shape10"
         Tab(1).Control(1).Enabled=   0   'False
         Tab(1).Control(2)=   "lblReq(4)"
         Tab(1).Control(2).Enabled=   0   'False
         Tab(1).Control(3)=   "lblReq(6)"
         Tab(1).Control(3).Enabled=   0   'False
         Tab(1).Control(4)=   "lblReq(8)"
         Tab(1).Control(4).Enabled=   0   'False
         Tab(1).Control(5)=   "lblReq(10)"
         Tab(1).Control(5).Enabled=   0   'False
         Tab(1).Control(6)=   "lblReq(2)"
         Tab(1).Control(6).Enabled=   0   'False
         Tab(1).Control(7)=   "lblReq(3)"
         Tab(1).Control(7).Enabled=   0   'False
         Tab(1).Control(8)=   "lblReq(5)"
         Tab(1).Control(8).Enabled=   0   'False
         Tab(1).Control(9)=   "pctOuter"
         Tab(1).Control(9).Enabled=   0   'False
         Tab(1).ControlCount=   10
         TabCaption(2)   =   "Collection Details"
         TabPicture(2)   =   "frmPRA.frx":0038
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "msfInvDtls"
         Tab(2).Control(1)=   "Shape3"
         Tab(2).ControlCount=   2
         Begin VB.TextBox txtRemarks 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   -73320
            MaxLength       =   50
            TabIndex        =   52
            Top             =   2770
            Width           =   4320
         End
         Begin VB.TextBox txtPRANo 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   -73320
            MaxLength       =   50
            TabIndex        =   8
            Tag             =   "PRA No"
            Top             =   1575
            Width           =   1800
         End
         Begin VB.TextBox txtBankName 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   -73320
            MaxLength       =   50
            TabIndex        =   13
            Tag             =   "Bank Name"
            Top             =   2480
            Width           =   4320
         End
         Begin VB.TextBox txtChequeNo 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   -73320
            MaxLength       =   50
            TabIndex        =   11
            Tag             =   "Cheque No"
            Top             =   2180
            Width           =   1800
         End
         Begin VB.PictureBox pctOuter 
            Appearance      =   0  'Flat
            ForeColor       =   &H80000008&
            Height          =   2220
            Left            =   240
            ScaleHeight     =   2190
            ScaleWidth      =   10635
            TabIndex        =   36
            Top             =   1080
            Width           =   10665
            Begin VB.VScrollBar VScrollBilling 
               Height          =   270
               Left            =   10320
               TabIndex        =   40
               Top             =   0
               Width           =   255
            End
            Begin VB.PictureBox pctInner 
               Appearance      =   0  'Flat
               BorderStyle     =   0  'None
               ForeColor       =   &H80000008&
               Height          =   285
               Left            =   -120
               ScaleHeight     =   285
               ScaleWidth      =   10335
               TabIndex        =   37
               Top             =   0
               Width           =   10335
               Begin VB.TextBox txtDed 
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
                  Left            =   8880
                  MaxLength       =   9
                  TabIndex        =   21
                  Top             =   0
                  Width           =   1095
               End
               Begin VB.TextBox txtpraAmt 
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
                  Left            =   6480
                  MaxLength       =   9
                  TabIndex        =   19
                  Top             =   0
                  Width           =   1215
               End
               Begin VB.TextBox txtTDSAmt 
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
                  Left            =   7680
                  MaxLength       =   9
                  TabIndex        =   20
                  Top             =   0
                  Width           =   1215
               End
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
                  Height          =   285
                  Index           =   0
                  Left            =   120
                  Locked          =   -1  'True
                  MaxLength       =   40
                  TabIndex        =   14
                  TabStop         =   0   'False
                  Top             =   0
                  Width           =   495
               End
               Begin VB.TextBox txtCntNo 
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
                  Left            =   600
                  Locked          =   -1  'True
                  MaxLength       =   40
                  TabIndex        =   15
                  Tag             =   "Item Code"
                  Top             =   0
                  Width           =   1335
               End
               Begin VB.TextBox txtInvNo 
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
                  Left            =   2160
                  Locked          =   -1  'True
                  MaxLength       =   40
                  TabIndex        =   16
                  Tag             =   "Description"
                  ToolTipText     =   "Maximum Length 40"
                  Top             =   0
                  Width           =   1455
               End
               Begin VB.TextBox txtInvDt 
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
                  Height          =   285
                  Index           =   0
                  Left            =   3840
                  Locked          =   -1  'True
                  MaxLength       =   40
                  TabIndex        =   17
                  Tag             =   "Quantity"
                  Top             =   0
                  Width           =   1455
               End
               Begin VB.TextBox txtInvAmt 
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
                  Left            =   5280
                  Locked          =   -1  'True
                  MaxLength       =   9
                  TabIndex        =   18
                  Top             =   0
                  Width           =   1215
               End
               Begin VB.Image imgHelpInvNo 
                  Appearance      =   0  'Flat
                  BorderStyle     =   1  'Fixed Single
                  Height          =   285
                  Index           =   0
                  Left            =   3600
                  Stretch         =   -1  'True
                  Top             =   0
                  Width           =   255
               End
               Begin VB.Image imgHelpCntNo 
                  Appearance      =   0  'Flat
                  BorderStyle     =   1  'Fixed Single
                  Height          =   285
                  Index           =   0
                  Left            =   1920
                  Stretch         =   -1  'True
                  Top             =   0
                  Width           =   255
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
                  Left            =   9960
                  TabIndex        =   39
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
                  Left            =   10155
                  TabIndex        =   38
                  ToolTipText     =   "Click Here To Remove The Item"
                  Top             =   30
                  Width           =   135
               End
            End
         End
         Begin VB.OptionButton optCheque 
            Caption         =   "Cheque/DD"
            Height          =   255
            Left            =   -72360
            TabIndex        =   2
            Top             =   600
            Width           =   1455
         End
         Begin VB.OptionButton optCash 
            Caption         =   "Cash"
            Height          =   255
            Left            =   -73320
            TabIndex        =   1
            Top             =   600
            Value           =   -1  'True
            Width           =   735
         End
         Begin VB.TextBox txtdept 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   -73320
            MaxLength       =   50
            TabIndex        =   6
            Tag             =   "departmenrt Name"
            Top             =   1275
            Width           =   1800
         End
         Begin VB.TextBox txtarea 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   -70800
            MaxLength       =   50
            TabIndex        =   7
            Tag             =   "Area"
            Top             =   1275
            Width           =   1800
         End
         Begin VB.TextBox txtCustomerName 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   -73320
            MaxLength       =   50
            TabIndex        =   5
            Tag             =   "Customer Name"
            Top             =   960
            Width           =   4080
         End
         Begin VB.TextBox txtsearch 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   -67800
            MaxLength       =   50
            TabIndex        =   3
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   540
            Width           =   3840
         End
         Begin VB.TextBox txtPraAmount 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   -73320
            MaxLength       =   50
            TabIndex        =   10
            Tag             =   "PRA Amount"
            Top             =   1875
            Width           =   1800
         End
         Begin MSComCtl2.DTPicker dtpInvDt 
            Height          =   285
            Left            =   -70800
            TabIndex        =   9
            Top             =   1575
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   503
            _Version        =   393216
            Format          =   55836673
            CurrentDate     =   37631
         End
         Begin MSComctlLib.ListView lstCustomer 
            Height          =   4575
            Left            =   -68760
            TabIndex        =   4
            Top             =   900
            Width           =   4815
            _ExtentX        =   8493
            _ExtentY        =   8070
            View            =   3
            LabelWrap       =   -1  'True
            HideSelection   =   0   'False
            FullRowSelect   =   -1  'True
            GridLines       =   -1  'True
            _Version        =   393217
            ForeColor       =   -2147483640
            BackColor       =   -2147483643
            BorderStyle     =   1
            Appearance      =   0
            NumItems        =   6
            BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               Text            =   "CustomerName "
               Object.Width           =   3175
            EndProperty
            BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   1
               Text            =   "Branch/Dept"
               Object.Width           =   2646
            EndProperty
            BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   2
               Text            =   "Area"
               Object.Width           =   2558
            EndProperty
            BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   3
               Text            =   "Custcode"
               Object.Width           =   0
            EndProperty
            BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   4
               Text            =   "DeptCode"
               Object.Width           =   0
            EndProperty
            BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   5
               Text            =   "AreaCode"
               Object.Width           =   0
            EndProperty
         End
         Begin MSFlexGridLib.MSFlexGrid msfInvDtls 
            Height          =   3495
            Left            =   -74760
            TabIndex        =   50
            Top             =   720
            Width           =   10815
            _ExtentX        =   19076
            _ExtentY        =   6165
            _Version        =   393216
            Cols            =   6
            FixedRows       =   0
            FixedCols       =   0
            ForeColor       =   0
            BackColorBkg    =   16777215
            GridColor       =   8421504
            AllowUserResizing=   1
            Appearance      =   0
         End
         Begin MSComCtl2.DTPicker dtpChequeDt 
            Height          =   285
            Left            =   -70800
            TabIndex        =   12
            Top             =   2160
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   503
            _Version        =   393216
            Format          =   55836673
            CurrentDate     =   37631
         End
         Begin VB.Label lblReq 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000004&
            Caption         =   "Other Ded."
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
            Index           =   5
            Left            =   8955
            TabIndex        =   54
            Top             =   720
            Width           =   1065
         End
         Begin VB.Label lblCaptionCustomer 
            AutoSize        =   -1  'True
            Caption         =   "Remarks"
            ForeColor       =   &H80000007&
            Height          =   195
            Index           =   0
            Left            =   -74760
            TabIndex        =   53
            Top             =   2820
            Width           =   765
         End
         Begin VB.Label lblReq 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000004&
            Caption         =   "PRA Amt"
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
            Index           =   3
            Left            =   6810
            TabIndex        =   51
            Top             =   720
            Width           =   855
         End
         Begin VB.Shape Shape3 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   3705
            Left            =   -74880
            Top             =   600
            Width           =   11055
         End
         Begin VB.Label lblCaptionCustomer 
            AutoSize        =   -1  'True
            Caption         =   "Bank Name"
            ForeColor       =   &H80000007&
            Height          =   195
            Index           =   4
            Left            =   -74760
            TabIndex        =   49
            Top             =   2525
            Width           =   990
         End
         Begin VB.Label lblCaptionCustomer 
            AutoSize        =   -1  'True
            Caption         =   "Date"
            ForeColor       =   &H80000007&
            Height          =   195
            Index           =   3
            Left            =   -71400
            TabIndex        =   48
            Top             =   2205
            Width           =   405
         End
         Begin VB.Label lblCaptionCustomer 
            AutoSize        =   -1  'True
            Caption         =   "Cheque No/DD"
            ForeColor       =   &H80000007&
            Height          =   195
            Index           =   2
            Left            =   -74760
            TabIndex        =   47
            Top             =   2205
            Width           =   1290
         End
         Begin VB.Label lblReq 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000004&
            Caption         =   "TDS Amt"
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
            Index           =   2
            Left            =   7890
            TabIndex        =   46
            Top             =   720
            Width           =   855
         End
         Begin VB.Label lblReq 
            Appearance      =   0  'Flat
            BackColor       =   &H80000004&
            Caption         =   "Contract No"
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
            Left            =   840
            TabIndex        =   45
            Top             =   720
            Width           =   1185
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
            Left            =   240
            TabIndex        =   44
            Top             =   720
            Width           =   465
         End
         Begin VB.Label lblReq 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H80000004&
            Caption         =   "Invoice  No"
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
            Left            =   2640
            TabIndex        =   43
            Top             =   720
            Width           =   1125
         End
         Begin VB.Label lblReq 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H80000004&
            Caption         =   "Invoice Date"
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
            Left            =   4080
            TabIndex        =   42
            Top             =   720
            Width           =   1275
         End
         Begin VB.Shape Shape10 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   3015
            Left            =   120
            Top             =   480
            Width           =   10935
         End
         Begin VB.Label lblReq 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000004&
            Caption         =   "Inv Amt"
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
            Left            =   5640
            TabIndex        =   41
            Top             =   720
            Width           =   795
         End
         Begin VB.Shape Shape2 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   5235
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
            Left            =   -68775
            TabIndex        =   31
            Top             =   585
            Width           =   945
         End
         Begin VB.Label lblArea 
            AutoSize        =   -1  'True
            Caption         =   "Area"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   -71400
            TabIndex        =   30
            Top             =   1320
            Width           =   405
         End
         Begin VB.Label lblDept 
            AutoSize        =   -1  'True
            Caption         =   "Dept. / Branch"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   -74760
            TabIndex        =   29
            Top             =   1320
            Width           =   1260
         End
         Begin VB.Label lblCustName 
            AutoSize        =   -1  'True
            Caption         =   "Customer Name"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   -74760
            TabIndex        =   28
            Top             =   1005
            Width           =   1395
         End
         Begin VB.Image imgHelpCust 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   -69255
            Stretch         =   -1  'True
            Top             =   960
            Width           =   255
         End
         Begin VB.Label Label1 
            Caption         =   "Date"
            Height          =   255
            Left            =   -71400
            TabIndex        =   27
            Top             =   1590
            Width           =   495
         End
         Begin VB.Label lblCaptionCustomer 
            AutoSize        =   -1  'True
            Caption         =   "PRA No"
            ForeColor       =   &H80000007&
            Height          =   195
            Index           =   6
            Left            =   -74760
            TabIndex        =   26
            Top             =   1620
            Width           =   630
         End
         Begin VB.Label lblCaptionCustomer 
            AutoSize        =   -1  'True
            Caption         =   "PRA Amount"
            ForeColor       =   &H80000007&
            Height          =   195
            Index           =   7
            Left            =   -74760
            TabIndex        =   25
            Top             =   1920
            Width           =   1065
         End
      End
      Begin VB.Label lblCust 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000004&
         Caption         =   "Payment Receipt Advice"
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
         Left            =   4845
         TabIndex        =   35
         Top             =   240
         Width           =   2385
      End
      Begin VB.Label lblReq 
         AutoSize        =   -1  'True
         Caption         =   "Required"
         Height          =   195
         Index           =   0
         Left            =   480
         TabIndex        =   34
         Top             =   6480
         Width           =   765
      End
      Begin VB.Label lblCustomer 
         AutoSize        =   -1  'True
         Caption         =   "Enquiry ID"
         Height          =   195
         Index           =   0
         Left            =   2880
         TabIndex        =   33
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
         TabIndex        =   32
         Top             =   6480
         Width           =   105
      End
      Begin VB.Shape Shape1 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   6705
         Left            =   120
         Top             =   120
         Width           =   11535
      End
   End
End
Attribute VB_Name = "frmPRA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Program for Billing Form
'Programmer    :    Joseph John
'Date Created  :    13-Jan-2003
'Date Completed:    15-Jan-2003

Option Explicit

Dim strMode As String
Dim strArrCtrl() As String

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdok_Click()
Dim iLoop As Integer
Dim dblAmount As Double

     If getformValidate(Me, txtCustomerName, txtPRANo, txtPraAmount) = False Then
        SSTPRA.Tab = 0
        Exit Sub
     End If
     
     If Trim(txtChequeNo) <> "" Or Trim(txtBankName) <> "" Then
        If getformValidate(Me, txtChequeNo, txtBankName) = False Then
           SSTPRA.Tab = 0
           Exit Sub
        End If
     End If
     
     For iLoop = 0 To txtBillSNo.count - 1
         
         If Trim(txtCntNo(iLoop)) = "" Then
            Call doMsgDisplay("ASSL2025", "Contract No")
            If txtCntNo(iLoop).Enabled = True Then txtCntNo(iLoop).SetFocus
            SSTPRA.Tab = 1
            Exit Sub
            
         ElseIf Trim(txtInvNo(iLoop)) = "" Then
            Call doMsgDisplay("ASSL2025", "Invoice No")
            If txtInvNo(iLoop).Enabled = True Then txtInvNo(iLoop).SetFocus
            SSTPRA.Tab = 1
            Exit Sub
            
         ElseIf Trim(txtInvDt(iLoop)) = "" Then
            Call doMsgDisplay("ASSL2025", "Invoice Date")
            If txtInvDt(iLoop).Enabled = True Then txtInvDt(iLoop).SetFocus
            SSTPRA.Tab = 1
            Exit Sub
            
         ElseIf Trim(txtInvAmt(iLoop)) = "" Then
            Call doMsgDisplay("ASSL2025", "Invoice Amount")
            If txtInvAmt(iLoop).Enabled = True Then txtInvAmt(iLoop).SetFocus
            SSTPRA.Tab = 1
            Exit Sub
            
         ElseIf Trim(txtpraAmt(iLoop)) = "" Then
            Call doMsgDisplay("ASSL2025", "PRA Amount")
            If txtpraAmt(iLoop).Enabled = True Then txtpraAmt(iLoop).SetFocus
            SSTPRA.Tab = 1
            Exit Sub
         
         ElseIf Trim(txtTDSAmt(iLoop)) = "" Then
            Call doMsgDisplay("ASSL2025", "TDS Amount")
            If txtTDSAmt(iLoop).Enabled = True Then txtTDSAmt(iLoop).SetFocus
            SSTPRA.Tab = 1
            Exit Sub
            
         End If
     Next iLoop
     
     For iLoop = 0 To txtBillSNo.count - 1
         dblAmount = dblAmount + Val(txtpraAmt(iLoop)) + Val(txtTDSAmt(iLoop)) + Val(txtDed(iLoop))
     Next iLoop
     
     If dblAmount <> Val(txtPraAmount) Then
        Call doMsgDisplay("ASSL9999", "PRA Amount Should Be Equal To Total Amount")
        SSTPRA.Tab = 1
        Exit Sub
     End If
     
     If doDbInsert Then
        Call doMsgDisplay("ASSL2023")
        Unload Me
     End If
End Sub

Private Function doDbInsert() As Boolean

Dim adrsBill As New ADODB.Recordset
Dim strsql As String
Dim strFlag As String
Dim iLoop As Integer
Dim jLoop As Integer
Dim dblRecId As Double
Dim dblBalAmount As Double
Dim balaceamount As Double
Dim paidamount  As Double
                     
If optCash.Value = True Then
   strFlag = "C"
ElseIf optCheque.Value = True Then
   strFlag = "CH"
End If

On Error GoTo ErrHand
        
    adcnDb.BeginTrans
        
    Call doDocgen("PRA", True)
    dblRecId = udtdocInfo.docRecordNo
    
    strsql = " Insert InTo pra_header  (N_RecordID,T_PraNo,D_Pradate,T_CustCode,T_AreaCode," & _
             " T_DeptCode, T_ChequeFlag, " & _
             " T_Praamount,Cheque_Return,T_SourceId,D_Updateddate,T_Year,t_remarks "
    
    If Trim(txtChequeNo) <> "" Then strsql = strsql & " ,T_ChequeNo,D_Chequedate,T_Bank "
    
    strsql = strsql & " )  VALUES   "

    strsql = strsql & " (" & dblRecId & ",'" & Trim(txtPRANo) & "'," & _
            " " & glblDateConnect & Format(dtpInvDt, glblDateFormat) & glblDateConnect & ", " & _
            " '" & lblCustName.Tag & "','" & lblArea.Tag & "','" & lblDept.Tag & "','" & strFlag & "'," & _
            " " & Val(txtPraAmount) & ", 'N','" & udtsourceInfo.strSourceID & "', " & _
            " " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & "," & _
            " '" & Year(glblServerDate) & "' , '" & Trim(txtRemarks) & "' "

    If Trim(txtChequeNo) <> "" Then strsql = strsql & " ,'" & Trim(txtChequeNo) & "', " & _
            " " & glblDateConnect & Format(dtpChequeDt, glblDateFormat) & glblDateConnect & ", " & _
            " '" & Trim(txtBankName) & "'"
    
    strsql = strsql & " )"
    
    If doSqlInsert(strsql) = False Then GoTo ErrHand
    doDbInsert = True
    
    For iLoop = 0 To txtBillSNo.count - 1
        strsql = " Insert InTo pra_details (N_RecordID,T_InvoiceNo,D_Invoicedate,T_ContractNumber," & _
                 " N_Invoiceamount,N_TDSamount,T_SourceID,T_Year,N_Otherded)  VALUES  ( " & _
                 " " & dblRecId & ",'" & Trim(txtInvNo(iLoop)) & "', " & _
                 " " & glblDateConnect & Format(txtInvDt(iLoop), glblDateFormat) & glblDateConnect & ", " & _
                 " '" & Trim(txtCntNo(iLoop)) & "'," & Val(txtpraAmt(iLoop)) & "," & _
                 " " & Val(txtTDSAmt(iLoop)) & ",'" & udtsourceInfo.strSourceID & "'," & _
                 " '" & Year(glblServerDate) & "'," & Val(txtDed(iLoop)) & " ) "

        If doSqlInsert(strsql) = False Then GoTo ErrHand
        
        strsql = " Select N_BillingNo,N_InvoiceAmount,N_Paidamount,N_Balanceamount " & _
                 " From pra_billing where T_InvoiceNo = '" & Trim(txtInvNo(iLoop)) & "' " & _
                 " order by N_BillingNo "
                 
        Call doSqlSelect(strsql, adrsBill)
        If adrsBill.RecordCount > 0 Then
           adrsBill.MoveFirst
           
           dblBalAmount = Val(txtpraAmt(iLoop)) + Val(txtTDSAmt(iLoop))
           For jLoop = 1 To adrsBill.RecordCount
               If adrsBill("N_Balanceamount") <> "" Then
                  If adrsBill("N_Balanceamount") <= dblBalAmount And dblBalAmount > 0 Then
                     balaceamount = 0
                     paidamount = Val(adrsBill("N_Paidamount")) + adrsBill("N_Balanceamount")
                     dblBalAmount = dblBalAmount - adrsBill("N_Balanceamount")
                  ElseIf adrsBill("N_Balanceamount") > dblBalAmount Then
                     balaceamount = Val(adrsBill("N_Balanceamount")) - dblBalAmount
                     paidamount = Val(adrsBill("N_Paidamount")) + dblBalAmount
                     dblBalAmount = 0
                  End If
               
               strsql = " Update  pra_billing  set N_Paidamount = " & paidamount & " ," & _
                        " N_Balanceamount = " & balaceamount & " where  T_InvoiceNo = '" & Trim(txtInvNo(iLoop)) & "' " & _
                        " AND  N_BillingNo = " & adrsBill("N_BillingNo") & " "
               
               Call doSqlUpdate(strsql)
               End If
               adrsBill.MoveNext
               If dblBalAmount = 0 Then Exit For
           Next jLoop
        End If
    Next iLoop
          
    adcnDb.CommitTrans
    doDbInsert = True
    Exit Function
    
ErrHand:
    adcnDb.RollbackTrans
    Call doMsgDisplay("ASSL2016")
    doDbInsert = False
    
End Function

Private Function doEnableCheque(blnFlag As Boolean)
    txtChequeNo.Enabled = blnFlag
    dtpChequeDt.Enabled = blnFlag
    txtBankName.Enabled = blnFlag
End Function

Private Sub dtpChequeDt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub dtpInvDt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub Form_Load()
    Call doFormSettings(Me)
    Call doGridSet
    optCash.Value = True
    Call doEnableCheque(False)
    txtChequeNo = ""
    txtBankName = ""
    txtBillSNo(0) = 1
    SSTPRA.Tab = 0
End Sub


Private Function doGridSet()
Dim iLoop As Integer

With msfInvDtls
     .Clear
     .BackColor = udtscreenInfo.lvwBackColor
     .GridLinesFixed = flexGridFlat
     .Font = glblFontName
     .Rows = 1
     .Row = 0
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
     .ColWidth(0) = 1500
     .Text = "PRA No"
     
     .Col = 1
     .ColWidth(1) = 1600
     .Text = "PRA Date"
     
     .Col = 2
     .ColWidth(2) = 1500
     .Text = "PRA Amount"
                
     .Col = 3
     .ColWidth(3) = 1500
     .Text = "Cheque No"
     
     .Col = 4
     .ColWidth(4) = 1600
     .Text = "Cheque Date"
     
     .Col = 5
     .ColWidth(5) = 2700
     .Text = "Bank Name"
          
     
End With
End Function


Private Sub imgHelpCntNo_Click(Index As Integer)
    Call doSelContract(True, Index)
End Sub

Private Function doSelContract(blnFlag As Boolean, Index As Integer)
Dim adrsBill As New ADODB.Recordset
Dim strsql As String


    If Trim(txtCustomerName) <> "" Then
       strsql = " Select T_AMCContractNumber,T_AMCContractNumber  from tbl_amc_header " & _
                " Where T_CustCode ='" & Trim(lblCustName.Tag) & "'  AND  " & _
                " T_AreaCode ='" & Trim(lblArea.Tag) & "' AND T_DeptCode ='" & Trim(lblDept.Tag) & "'"
            
       Call frmLstVew.dolvwcommonadd(strsql, "Contract List", Replace(Trim(txtCntNo(Index)), "'", "''"), blnFlag)
       txtCntNo(Index) = strSelName
    End If
    
End Function

Private Function doSelInvoice(blnFlag As Boolean, Index As Integer)
Dim adrsInvoice As New ADODB.Recordset
Dim strRedItem As String
Dim strsql As String
Dim iLoop As Integer

For iLoop = 0 To txtBillSNo.count - 1
    If iLoop <> Index Then strRedItem = strRedItem & "," & txtInvNo(iLoop)
Next iLoop
    strRedItem = Mid(strRedItem, 2)
    strRedItem = Replace(strRedItem, ",", "','")
    
strsql = " Select  distinct T_InvoiceNo,T_InvoiceNo FROM  Pra_Billing  " & _
         " Where T_ContractNumber ='" & txtCntNo(Index) & "' " 'And N_Balanceamount > 0  "
If strRedItem <> "" Then strsql = strsql & " AND T_InvoiceNo not in ( '" & strRedItem & "')"
    
        Call frmLstVew.dolvwcommonadd(strsql, "Contract List", Replace(Trim(txtInvNo(Index)), "'", "''"), blnFlag)
        txtInvNo(Index) = strSelName
        If strSelName <> "" Then
           strsql = "Select sum(N_InvoiceAmount) as Amt,max(D_InvoiceDate) as maxDate from  Pra_Billing where T_InvoiceNo ='" & strSelName & "'"
           Call doSqlSelect(strsql, adrsInvoice)
           
           If adrsInvoice.RecordCount > 0 Then
              txtInvAmt(Index) = adrsInvoice("Amt")
              txtInvDt(Index) = Format(adrsInvoice("maxDate"), glblDateFormat)
           End If
           
           strsql = " Select sum(N_InvoiceAmount + N_TDSamount) as Amt from  Pra_details " & _
                    " where T_InvoiceNo ='" & strSelName & "'"
           Call doSqlSelect(strsql, adrsInvoice)
           If adrsInvoice.RecordCount > 0 Then
              If adrsInvoice("Amt") <> "" Then txtInvAmt(Index).Tag = adrsInvoice("Amt")
           End If
           
        End If
End Function

Private Sub imgHelpCust_Click()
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
        With lstCustomer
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

Private Sub imgHelpInvNo_Click(Index As Integer)
    Call doSelInvoice(True, Index)
End Sub

Private Sub lblAdd_Click(Index As Integer)
    Call doAddCtrls
End Sub

Private Function doAddCtrls()
Dim intIndx As Integer
intIndx = txtBillSNo.count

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

Load txtCntNo(intIndx)
     txtCntNo(intIndx).Top = txtCntNo(intIndx - 1).Top + txtCntNo(intIndx - 1).Height
     txtCntNo(intIndx).Left = txtCntNo(intIndx - 1).Left
     txtCntNo(intIndx).Container = pctInner
     txtCntNo(intIndx) = ""
     txtCntNo(intIndx).TabIndex = txtBillSNo(intIndx).TabIndex + 1
     txtCntNo(intIndx).Visible = True

Load imgHelpCntNo(intIndx)
     imgHelpCntNo(intIndx).Top = imgHelpCntNo(intIndx - 1).Top + imgHelpCntNo(intIndx - 1).Height
     imgHelpCntNo(intIndx).Left = imgHelpCntNo(intIndx - 1).Left
     imgHelpCntNo(intIndx).Container = pctInner
     imgHelpCntNo(intIndx).Visible = True
     
Load txtInvNo(intIndx)
     txtInvNo(intIndx).Top = txtInvNo(intIndx - 1).Top + txtInvNo(intIndx - 1).Height
     txtInvNo(intIndx).Left = txtInvNo(intIndx - 1).Left
     txtInvNo(intIndx).Container = pctInner
     txtInvNo(intIndx) = ""
     txtInvNo(intIndx).TabIndex = txtCntNo(intIndx).TabIndex + 1
     txtInvNo(intIndx).Visible = True

Load imgHelpInvNo(intIndx)
     imgHelpInvNo(intIndx).Top = imgHelpInvNo(intIndx - 1).Top + imgHelpInvNo(intIndx - 1).Height
     imgHelpInvNo(intIndx).Left = imgHelpInvNo(intIndx - 1).Left
     imgHelpInvNo(intIndx).Container = pctInner
     imgHelpInvNo(intIndx).Visible = True
     
Load txtInvDt(intIndx)
    txtInvDt(intIndx).Top = txtInvDt(intIndx - 1).Top + txtInvDt(intIndx - 1).Height
    txtInvDt(intIndx).Left = txtInvDt(intIndx - 1).Left
    txtInvDt(intIndx).Container = pctInner
    txtInvDt(intIndx) = ""
    txtInvDt(intIndx).TabIndex = txtCntNo(intIndx).TabIndex + 1
    txtInvDt(intIndx).Visible = True
     
     
Load txtInvAmt(intIndx)
    txtInvAmt(intIndx).Top = txtInvAmt(intIndx - 1).Top + txtInvAmt(intIndx - 1).Height
    txtInvAmt(intIndx).Left = txtInvAmt(intIndx - 1).Left
    txtInvAmt(intIndx).Container = pctInner
    txtInvAmt(intIndx) = ""
    txtInvAmt(intIndx).TabIndex = txtCntNo(intIndx).TabIndex + 1
    txtInvAmt(intIndx).Visible = True
          
          
Load txtpraAmt(intIndx)
    txtpraAmt(intIndx).Top = txtpraAmt(intIndx - 1).Top + txtpraAmt(intIndx - 1).Height
    txtpraAmt(intIndx).Left = txtpraAmt(intIndx - 1).Left
    txtpraAmt(intIndx).Container = pctInner
    txtpraAmt(intIndx) = ""
    txtpraAmt(intIndx).TabIndex = txtInvAmt(intIndx).TabIndex + 1
    txtpraAmt(intIndx).Visible = True
          
          
Load txtTDSAmt(intIndx)
    txtTDSAmt(intIndx).Top = txtTDSAmt(intIndx - 1).Top + txtTDSAmt(intIndx - 1).Height
    txtTDSAmt(intIndx).Left = txtTDSAmt(intIndx - 1).Left
    txtTDSAmt(intIndx).Container = pctInner
    txtTDSAmt(intIndx) = ""
    txtTDSAmt(intIndx).TabIndex = txtCntNo(intIndx).TabIndex + 1
    txtTDSAmt(intIndx).Visible = True
                    
Load txtDed(intIndx)
    txtDed(intIndx).Top = txtDed(intIndx - 1).Top + txtDed(intIndx - 1).Height
    txtDed(intIndx).Left = txtDed(intIndx - 1).Left
    txtDed(intIndx).Container = pctInner
    txtDed(intIndx) = ""
    txtDed(intIndx).TabIndex = txtTDSAmt(intIndx).TabIndex + 1
    txtDed(intIndx).Visible = True
     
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

Private Sub lblDelete_Click(Index As Integer)
    Call doDeleteCntrl(Index)
End Sub

Private Function doDeleteCntrl(Index As Integer)
Dim iLoop As Integer
    
    txtBillSNo(Index) = ""
    txtCntNo(Index) = ""
    txtInvNo(Index) = ""
    txtInvDt(Index) = ""
    txtInvAmt(Index) = ""
    txtpraAmt(Index) = ""
    txtTDSAmt(Index) = ""
    
    txtBillSNo(0) = 1
    
    If txtBillSNo.count > 1 Then
       
       For iLoop = Index To txtBillSNo.count - 2
           txtBillSNo(iLoop) = iLoop + 1
           txtCntNo(iLoop) = txtCntNo(iLoop + 1)
           txtInvNo(iLoop) = txtInvNo(iLoop + 1)
           txtInvDt(iLoop) = txtInvDt(iLoop + 1)
           txtInvAmt(iLoop) = txtInvAmt(iLoop + 1)
           txtpraAmt(iLoop) = txtpraAmt(iLoop + 1)
           txtTDSAmt(iLoop) = txtTDSAmt(iLoop + 1)
           txtDed(iLoop) = txtDed(iLoop + 1)
       Next iLoop
       
       pctInner.Height = pctInner.Height - txtBillSNo(0).Height
       If pctInner.Height < pctOuter.Height Then
          VScrollBilling.Height = VScrollBilling.Height - txtBillSNo(0).Height
       End If
       If txtBillSNo(0).Enabled = True Then txtBillSNo(0).SetFocus
       On Error Resume Next
       iLoop = txtBillSNo.count - 1
       Unload txtBillSNo(iLoop)
       Unload txtCntNo(iLoop)
       Unload txtInvNo(iLoop)
       Unload txtInvDt(iLoop)
       Unload txtInvAmt(iLoop)
       Unload txtpraAmt(iLoop)
       Unload txtTDSAmt(iLoop)
       Unload imgHelpCntNo(iLoop)
       Unload imgHelpInvNo(iLoop)
       Unload txtDed(iLoop)
       Unload lblAdd(iLoop)
       Unload lblDelete(iLoop)
    Else
       VScrollBilling.Height = txtBillSNo(0).Height
    End If
    pctInner.Top = 0


End Function


Private Sub lstCustomer_DblClick()
    If lstCustomer.SelectedItem Is Nothing Then Exit Sub
        
    txtCustomerName = lstCustomer.SelectedItem
    txtDept = lstCustomer.SelectedItem.SubItems(1)
    txtArea = lstCustomer.SelectedItem.SubItems(2)
    
    lblCustName.Tag = lstCustomer.SelectedItem.SubItems(3)
    lblDept.Tag = lstCustomer.SelectedItem.SubItems(4)
    lblArea.Tag = lstCustomer.SelectedItem.SubItems(5)
    
    Call doRemoveCntrl
    Call doSelRecord
    If txtCustomerName.Enabled = True Then txtCustomerName.SetFocus
    
End Sub

Private Function doSelRecord()
Dim adrsRecord As New ADODB.Recordset
Dim strsql As String
Dim iLoop As Integer
    
    msfInvDtls.Rows = 1
    
    strsql = " Select T_PraNo,D_Pradate,T_ChequeNo,D_Chequedate,T_Bank,T_Praamount From pra_header Where " & _
             " T_CustCode  ='" & lblCustName.Tag & "' And T_AreaCode ='" & lblArea.Tag & "' " & _
             " AND  T_DeptCode ='" & lblDept.Tag & "'"
    Call doSqlSelect(strsql, adrsRecord)
    
    If adrsRecord.RecordCount > 0 Then
       For iLoop = 1 To adrsRecord.RecordCount
           msfInvDtls.Rows = msfInvDtls.Rows + 1
           If adrsRecord("T_PraNo") <> "" Then msfInvDtls.TextMatrix(iLoop, 0) = adrsRecord("T_PraNo")
           If adrsRecord("D_Pradate") <> "" Then msfInvDtls.TextMatrix(iLoop, 1) = Format(adrsRecord("D_Pradate"), glblDateFormat)
           If adrsRecord("T_Praamount") <> "" Then msfInvDtls.TextMatrix(iLoop, 2) = adrsRecord("T_Praamount")
           If adrsRecord("T_ChequeNo") <> "" Then msfInvDtls.TextMatrix(iLoop, 3) = adrsRecord("T_ChequeNo")
           If adrsRecord("D_Chequedate") <> "" Then msfInvDtls.TextMatrix(iLoop, 4) = Format(adrsRecord("D_Chequedate"), glblDateFormat)
           If adrsRecord("T_Bank") <> "" Then msfInvDtls.TextMatrix(iLoop, 5) = adrsRecord("T_Bank")
           adrsRecord.MoveNext
       Next iLoop
    End If

End Function

Private Function doRemoveCntrl()
Dim iLoop As Integer
    
    txtBillSNo(0) = ""
    txtCntNo(0) = ""
    txtInvNo(0) = ""
    txtInvDt(0) = ""
    txtInvAmt(0) = ""
    txtpraAmt(0) = ""
    txtTDSAmt(0) = ""
    
    txtBillSNo(0) = 1
    
    If txtBillSNo.count > 1 Then
       For iLoop = 1 To txtBillSNo.count - 1
           Unload txtBillSNo(iLoop)
           Unload txtCntNo(iLoop)
           Unload txtInvNo(iLoop)
           Unload txtInvDt(iLoop)
           Unload txtInvAmt(iLoop)
           Unload txtpraAmt(iLoop)
           Unload txtTDSAmt(iLoop)
           Unload imgHelpCntNo(iLoop)
           Unload imgHelpInvNo(iLoop)
           Unload lblAdd(iLoop)
           Unload lblDelete(iLoop)
       Next iLoop
    End If
    pctInner.Top = 0
    VScrollBilling.Height = txtBillSNo(0).Height

End Function


Private Sub lstCustomer_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Call lstCustomer_DblClick
End Sub

Private Sub optCash_Click()
    Call doEnableCheque(False)
    txtChequeNo = ""
    txtBankName = ""
End Sub

Private Sub optCheque_Click()
    Call doEnableCheque(True)
End Sub


Private Sub txtDed_KeyPress(Index As Integer, KeyAscii As Integer)
    Call doNumControl(KeyAscii, txtDed(Index))
End Sub

Private Sub txtinvamt_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtArea_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtBankName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtBillSNo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtChequeNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCntNo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustomerName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtInvDt_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtInvNo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtPraAmount_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtPraAmount_KeyPress(KeyAscii As Integer)
    Call doNumControl(KeyAscii, txtPraAmount)
End Sub

Private Sub txtpraAmt_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtpraAmt_KeyPress(Index As Integer, KeyAscii As Integer)
    Call doNumControl(KeyAscii, txtpraAmt(Index))
End Sub

Private Sub txtpraAmt_Validate(Index As Integer, Cancel As Boolean)
    If Val(txtpraAmt(Index)) + Val(txtTDSAmt(Index)) > Val(txtInvAmt(Index)) - Val(txtInvAmt(Index).Tag) Then
       Call doMsgDisplay("ASSL2021", "Total Amount", Val(txtInvAmt(Index)) - Val(txtInvAmt(Index).Tag))
       If txtpraAmt(Index).Enabled = True Then txtpraAmt(Index).SetFocus
       Cancel = True
    End If
End Sub

Private Sub txtPRANo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtsearch_Change()
    Call doSelCustomer
End Sub

Private Sub txtsearch_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtTDSAmt_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtTDSAmt_KeyPress(Index As Integer, KeyAscii As Integer)
    Call doNumControl(KeyAscii, txtTDSAmt(Index))
End Sub

Private Sub txtTDSAmt_Validate(Index As Integer, Cancel As Boolean)
    If Val(txtpraAmt(Index)) + Val(txtTDSAmt(Index)) > Val(txtInvAmt(Index)) - Val(txtInvAmt(Index).Tag) Then
       Call doMsgDisplay("ASSL2021", "Total Amount", Val(txtInvAmt(Index)) - Val(txtInvAmt(Index).Tag))
       If txtTDSAmt(Index).Enabled = True Then txtTDSAmt(Index).SetFocus
       Cancel = True
    End If
End Sub
