VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmBillInvoice 
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   7395
   ClientLeft      =   60
   ClientTop       =   345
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
   ScaleHeight     =   7395
   ScaleWidth      =   11970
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
      Begin VB.CommandButton cmdOk 
         Caption         =   "Ok"
         Height          =   300
         Left            =   9480
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   6600
         Width           =   1000
      End
      Begin VB.CommandButton cmdCancel 
         Appearance      =   0  'Flat
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   300
         Left            =   10560
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   6600
         Width           =   1000
      End
      Begin TabDlg.SSTab SSTInv 
         Height          =   5895
         Left            =   240
         TabIndex        =   19
         Top             =   480
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   10398
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         BackColor       =   12632256
         ForeColor       =   128
         TabCaption(0)   =   "Customer Details"
         TabPicture(0)   =   "frmBillInvoice.frx":0000
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "lblCaptionCustomer(5)"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "lblCaptionCustomer(4)"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "lblCaptionCustomer(3)"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "imgHelpContractNo"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "lblConNo"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "Shape2"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "Label6"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "lblArea"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "lblDept"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "lblCustName"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "imgHelpCustomer"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "Label1"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "lblCaptionCustomer(6)"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).Control(13)=   "Label2"
         Tab(0).Control(13).Enabled=   0   'False
         Tab(0).Control(14)=   "Label3"
         Tab(0).Control(14).Enabled=   0   'False
         Tab(0).Control(15)=   "lblInstallValue"
         Tab(0).Control(15).Enabled=   0   'False
         Tab(0).Control(16)=   "Label4"
         Tab(0).Control(16).Enabled=   0   'False
         Tab(0).Control(17)=   "lblCaptionCustomer(0)"
         Tab(0).Control(17).Enabled=   0   'False
         Tab(0).Control(18)=   "msfCntDtls"
         Tab(0).Control(18).Enabled=   0   'False
         Tab(0).Control(19)=   "lstCustomer"
         Tab(0).Control(19).Enabled=   0   'False
         Tab(0).Control(20)=   "txtBilledVal"
         Tab(0).Control(20).Enabled=   0   'False
         Tab(0).Control(21)=   "txtPaymentMode"
         Tab(0).Control(21).Enabled=   0   'False
         Tab(0).Control(22)=   "txtContractVal"
         Tab(0).Control(22).Enabled=   0   'False
         Tab(0).Control(23)=   "txtContractNo"
         Tab(0).Control(23).Enabled=   0   'False
         Tab(0).Control(24)=   "txtdept"
         Tab(0).Control(24).Enabled=   0   'False
         Tab(0).Control(25)=   "txtarea"
         Tab(0).Control(25).Enabled=   0   'False
         Tab(0).Control(26)=   "txtCustomerName"
         Tab(0).Control(26).Enabled=   0   'False
         Tab(0).Control(27)=   "txtsearch"
         Tab(0).Control(27).Enabled=   0   'False
         Tab(0).Control(28)=   "txtInvNo"
         Tab(0).Control(28).Enabled=   0   'False
         Tab(0).Control(29)=   "dtpInvDt"
         Tab(0).Control(29).Enabled=   0   'False
         Tab(0).Control(30)=   "txtInvoiceVal"
         Tab(0).Control(30).Enabled=   0   'False
         Tab(0).Control(31)=   "txtFromDate"
         Tab(0).Control(31).Enabled=   0   'False
         Tab(0).Control(32)=   "txtTodate"
         Tab(0).Control(32).Enabled=   0   'False
         Tab(0).Control(33)=   "txtInstallNo"
         Tab(0).Control(33).Enabled=   0   'False
         Tab(0).ControlCount=   34
         TabCaption(1)   =   "Existing Invoice Details"
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "msfInvDtls"
         Tab(1).Control(1)=   "Shape3"
         Tab(1).ControlCount=   2
         Begin VB.TextBox txtInstallNo 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1680
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   8
            Tag             =   "Install No"
            Top             =   1935
            Width           =   1800
         End
         Begin VB.TextBox txtTodate 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   4440
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   13
            Tag             =   "To Date"
            ToolTipText     =   "Maximum Length 50"
            Top             =   2540
            Width           =   1680
         End
         Begin VB.TextBox txtFromDate 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1680
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   12
            Tag             =   "From Date"
            Top             =   2540
            Width           =   1800
         End
         Begin VB.TextBox txtInvoiceVal 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   4440
            MaxLength       =   50
            TabIndex        =   9
            Tag             =   "Invoice Value"
            Top             =   1935
            Width           =   1680
         End
         Begin MSComCtl2.DTPicker dtpInvDt 
            Height          =   285
            Left            =   4440
            TabIndex        =   11
            Top             =   2235
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   503
            _Version        =   393216
            Format          =   22806529
            CurrentDate     =   37631
         End
         Begin VB.TextBox txtInvNo 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1680
            MaxLength       =   50
            TabIndex        =   10
            Tag             =   "Invoice No"
            Top             =   2240
            Width           =   1800
         End
         Begin VB.TextBox txtsearch 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   7200
            MaxLength       =   50
            TabIndex        =   20
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   540
            Width           =   3840
         End
         Begin VB.TextBox txtCustomerName 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1680
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   1
            Tag             =   "Customer Name"
            Top             =   720
            Width           =   4200
         End
         Begin VB.TextBox txtarea 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   4440
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   3
            Tag             =   "Area"
            ToolTipText     =   "Maximum Length 50"
            Top             =   1035
            Width           =   1680
         End
         Begin VB.TextBox txtdept 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1680
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   2
            Tag             =   "Department"
            ToolTipText     =   "Maximum Length 50"
            Top             =   1035
            Width           =   1800
         End
         Begin VB.TextBox txtContractNo 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1680
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   4
            Tag             =   "Contract No"
            ToolTipText     =   "Maximum Length 50"
            Top             =   1335
            Width           =   1560
         End
         Begin VB.TextBox txtContractVal 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   4440
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   5
            Tag             =   "Contract Value"
            ToolTipText     =   "Maximum Length 50"
            Top             =   1335
            Width           =   1680
         End
         Begin VB.TextBox txtPaymentMode 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   4440
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   7
            Tag             =   "Mode"
            ToolTipText     =   "Maximum Length 50"
            Top             =   1635
            Width           =   1680
         End
         Begin VB.TextBox txtBilledVal 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1680
            Locked          =   -1  'True
            MaxLength       =   50
            TabIndex        =   6
            Tag             =   "Billing Value"
            ToolTipText     =   "Maximum Length 50"
            Top             =   1635
            Width           =   1800
         End
         Begin MSComctlLib.ListView lstCustomer 
            Height          =   4815
            Left            =   6240
            TabIndex        =   21
            Top             =   900
            Width           =   4815
            _ExtentX        =   8493
            _ExtentY        =   8493
            LabelWrap       =   -1  'True
            HideSelection   =   -1  'True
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
               Text            =   "Deptcode"
               Object.Width           =   0
            EndProperty
            BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   5
               Text            =   "Areacode"
               Object.Width           =   0
            EndProperty
         End
         Begin MSFlexGridLib.MSFlexGrid msfCntDtls 
            Height          =   2415
            Left            =   240
            TabIndex        =   35
            Top             =   3240
            Width           =   5895
            _ExtentX        =   10398
            _ExtentY        =   4260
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
         Begin MSFlexGridLib.MSFlexGrid msfInvDtls 
            Height          =   3495
            Left            =   -74760
            TabIndex        =   37
            Top             =   600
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
         Begin VB.Label lblCaptionCustomer 
            AutoSize        =   -1  'True
            Caption         =   "Install No"
            ForeColor       =   &H80000007&
            Height          =   195
            Index           =   0
            Left            =   240
            TabIndex        =   38
            Top             =   1980
            Width           =   810
         End
         Begin VB.Shape Shape3 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   3705
            Left            =   -74880
            Top             =   480
            Width           =   11055
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000004&
            Caption         =   "Contract Details"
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
            Left            =   285
            TabIndex        =   36
            Top             =   3000
            Width           =   1575
         End
         Begin VB.Label lblInstallValue 
            AutoSize        =   -1  'True
            Caption         =   "Inv Value"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   3520
            TabIndex        =   34
            Top             =   1980
            Width           =   825
         End
         Begin VB.Label Label3 
            Caption         =   "To"
            Height          =   255
            Left            =   3520
            TabIndex        =   33
            Top             =   2555
            Width           =   255
         End
         Begin VB.Label Label2 
            Caption         =   "Bill From"
            Height          =   255
            Left            =   240
            TabIndex        =   32
            Top             =   2555
            Width           =   855
         End
         Begin VB.Label lblCaptionCustomer 
            AutoSize        =   -1  'True
            Caption         =   "Invoice No"
            ForeColor       =   &H80000007&
            Height          =   195
            Index           =   6
            Left            =   240
            TabIndex        =   31
            Top             =   2285
            Width           =   915
         End
         Begin VB.Label Label1 
            Caption         =   "Date"
            Height          =   255
            Left            =   3520
            TabIndex        =   30
            Top             =   2255
            Width           =   495
         End
         Begin VB.Image imgHelpCustomer 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   5865
            Stretch         =   -1  'True
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblCustName 
            AutoSize        =   -1  'True
            Caption         =   "Customer Name"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   240
            TabIndex        =   29
            Top             =   765
            Width           =   1395
         End
         Begin VB.Label lblDept 
            AutoSize        =   -1  'True
            Caption         =   "Dept. / Branch"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   240
            TabIndex        =   28
            Top             =   1080
            Width           =   1260
         End
         Begin VB.Label lblArea 
            AutoSize        =   -1  'True
            Caption         =   "Area"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   3520
            TabIndex        =   27
            Top             =   1080
            Width           =   405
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
            Left            =   6225
            TabIndex        =   26
            Top             =   585
            Width           =   945
         End
         Begin VB.Shape Shape2 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   5385
            Left            =   120
            Top             =   420
            Width           =   11055
         End
         Begin VB.Label lblConNo 
            AutoSize        =   -1  'True
            Caption         =   "Contract No"
            ForeColor       =   &H80000007&
            Height          =   195
            Left            =   240
            TabIndex        =   25
            Top             =   1380
            Width           =   1020
         End
         Begin VB.Image imgHelpContractNo 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   3225
            Stretch         =   -1  'True
            Top             =   1335
            Width           =   255
         End
         Begin VB.Label lblCaptionCustomer 
            AutoSize        =   -1  'True
            Caption         =   "Value"
            ForeColor       =   &H80000007&
            Height          =   195
            Index           =   3
            Left            =   3520
            TabIndex        =   24
            Top             =   1380
            Width           =   480
         End
         Begin VB.Label lblCaptionCustomer 
            AutoSize        =   -1  'True
            Caption         =   "Billed Value"
            ForeColor       =   &H80000007&
            Height          =   195
            Index           =   4
            Left            =   240
            TabIndex        =   23
            Top             =   1680
            Width           =   1005
         End
         Begin VB.Label lblCaptionCustomer 
            AutoSize        =   -1  'True
            Caption         =   "Mode"
            ForeColor       =   &H80000007&
            Height          =   195
            Index           =   5
            Left            =   3520
            TabIndex        =   22
            Top             =   1680
            Width           =   450
         End
      End
      Begin VB.Shape Shape1 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   6945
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
         TabIndex        =   18
         Top             =   6720
         Width           =   105
      End
      Begin VB.Label lblCustomer 
         AutoSize        =   -1  'True
         Caption         =   "Enquiry ID"
         Height          =   195
         Index           =   0
         Left            =   2880
         TabIndex        =   17
         Top             =   -3210
         Width           =   915
      End
      Begin VB.Label lblReq 
         AutoSize        =   -1  'True
         Caption         =   "Required"
         Height          =   195
         Index           =   0
         Left            =   480
         TabIndex        =   16
         Top             =   6720
         Width           =   765
      End
   End
End
Attribute VB_Name = "frmBillInvoice"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Program for Billing Form
'Programmer    :    Joseph John
'Date Created  :    13-Jan-2003
'Date Completed:

Option Explicit

Dim blnValidateFlag As Boolean
Dim strMode As String
Dim strArrCtrl() As String


Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdok_Click()
    
    If getformValidate(Me, txtCustomerName, txtContractNo, txtContractVal, txtBilledVal, txtInstallNo, txtInvoiceVal, txtInvNo) = False Then
       SSTInv.Tab = 0
       Exit Sub
    End If
    
    If Val(txtInvoiceVal) > Val(lblInstallValue.Tag) Then
       Call doMsgDisplay("ASSL2021", "Invoice Amount", Val(lblInstallValue.Tag))
       Exit Sub
    End If
    
    If doDbInsert = True Then
       Unload Me
    End If
End Sub

Private Function doDbInsert() As Boolean
Dim strsql As String
    
    strsql = " Insert InTo Pra_Billing (T_CustCode,T_AreaCode,T_DeptCode,T_ContractNumber," & _
            " N_BillingNo,T_InvoiceNo,D_InvoiceDate,N_InvoiceAmount,D_invstdate," & _
            " D_invenddate,N_Paidamount,N_Balanceamount,T_SourceID,D_Updateddate,T_Year) " & _
            " VALUES ( '" & lblCustName.Tag & "','" & lblArea.Tag & "','" & lblDept.Tag & "'," & _
            " '" & Trim(txtContractNo) & "'," & txtInstallNo & ",'" & txtInvNo & "'," & _
            " " & glblDateConnect & Format(dtpInvDt, glblDateFormat) & glblDateConnect & ", " & _
            " " & Val(txtInvoiceVal) & "," & _
            " " & glblDateConnect & Format(txtFromDate, glblDateFormat) & glblDateConnect & ", " & _
            " " & glblDateConnect & Format(txtTodate, glblDateFormat) & glblDateConnect & ", " & _
            " '0'," & Val(txtInvoiceVal) & ",'" & udtsourceInfo.strSourceID & "'," & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & "," & _
            " '" & Year(glblServerDate) & "')"

    If doSqlInsert(strsql) Then
       Call doMsgDisplay("ASSL2023")
       doDbInsert = True
    Else
       Call doMsgDisplay("ASSL2016")
       doDbInsert = False
    End If
End Function

Private Sub dtpInvDt_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub
'Private Sub Form_Activate()
'    If txtCustomerName.Enabled = True Then txtCustomerName.SetFocus
'End Sub

Private Sub Form_Load()
    Call doFormSettings(Me)
    Call doGridSet
    Call doInvDtlGridSet
End Sub



Private Function doGridSet()
Dim iLoop As Integer

With msfCntDtls
     .Clear
     .BackColor = udtscreenInfo.lvwBackColor
     .GridLinesFixed = flexGridFlat
     .Font = glblFontName
     .Rows = 1
     .Row = 0
     .RowHeight(0) = 400
     .Cols = 5
     
     For iLoop = 0 To 4
         .Col = iLoop
         .CellBackColor = RGB(255, 255, 200)
         .CellForeColor = RGB(132, 0, 0)
         .CellFontBold = True
         .CellAlignment = flexAlignCenterCenter
     Next
     .Col = 0
     .ColWidth(0) = 1000
     .Text = "Install No"
     
     .Col = 1
     .ColWidth(1) = 1200
     .Text = "From Date"
     
     .Col = 2
     .ColWidth(2) = 1200
     .Text = "To Date"
                 
     .Col = 3
     .ColWidth(3) = 1200
     .Text = "Due Date"
        
     .Col = 4
     .ColWidth(4) = 1200
     .Text = "Bill Amount"
     
     
End With
End Function


Private Function doInvDtlGridSet()
Dim iLoop As Integer

With msfInvDtls
     .Clear
     .BackColor = udtscreenInfo.lvwBackColor
     .GridLinesFixed = flexGridFlat
     .Font = glblFontName
     .Rows = 1
     .Row = 0
     .RowHeight(0) = 400
     .Cols = 7
     
     For iLoop = 0 To 6
         .Col = iLoop
         .CellBackColor = RGB(255, 255, 200)
         .CellForeColor = RGB(132, 0, 0)
         .CellFontBold = True
         .CellAlignment = flexAlignCenterCenter
     Next
     .Col = 0
     .ColWidth(0) = 1000
     .Text = "Install No"
     
     .Col = 1
     .ColWidth(1) = 1200
     .Text = "Invoice No"
     
     .Col = 2
     .ColWidth(2) = 1500
     .Text = "Invoice Date"
                 
     .Col = 3
     .ColWidth(3) = 1700
     .Text = "Invoice Amount"
        
     .Col = 4
     .ColWidth(4) = 1700
     .Text = "Bill From Date"
     
     .Col = 5
     .ColWidth(5) = 1500
     .Text = "Bill To Date"
     
      .Col = 6
     .ColWidth(6) = 1700
     .Text = "Balance Amount"
     
End With
End Function


Private Function doSelCustomer()
Dim adrsCommon As New ADODB.Recordset
Dim lstItmAdd As ListItem
Dim strsql As String


    strsql = " Select a.T_CustName,a.T_CustCode,a.T_AreaCode,a.T_DeptCode,b.T_AreaName," & _
             " c.T_DeptName  FROM tbl_Customer as a,tbl_CustArea as b,tbl_CustDept as c " & _
             " Where  a.T_AreaCode = b.T_AreaCode  AND  a.T_DeptCode = c.T_DeptCode   "
    If Trim(txtsearch) <> "" Then strsql = strsql & " AND  T_CustName like '" & Trim(txtsearch) & "%' "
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

Private Sub imgHelpContractNo_Click()
    msfCntDtls.Rows = 1
    msfInvDtls.Rows = 1
    Call doSelContract(True)
End Sub

Private Function doSelContract(blnFlag As Boolean)
Dim adrsBill As New ADODB.Recordset
Dim adrsDtls As New ADODB.Recordset
Dim strsql As String
Dim iLoop As Integer

    If Trim(txtCustomerName) <> "" Then
       strsql = " Select T_AMCContractNumber,T_AMCContractNumber  from tbl_amc_header " & _
                " Where T_CustCode ='" & Trim(lblCustName.Tag) & "'  AND  " & _
                " T_AreaCode ='" & Trim(lblArea.Tag) & "' AND T_DeptCode ='" & Trim(lblDept.Tag) & "'"
            
       Call frmLstVew.dolvwcommonadd(strsql, "Contract List", Replace(Trim(txtContractNo), "'", "''"), blnFlag)
       txtContractNo = strSelName
       lblConNo.Tag = strSelCode
    End If
    
    If strSelName <> "" Then
       strsql = " Select a.N_AMCContractValue,a.T_AMCContractNumber,a.N_BillAmount," & _
                " a.N_BillType,b.N_BillingNo," & _
                " b.D_From ,b.D_To, b.D_DueDate,b.N_Amount from tbl_amc_header as a ," & _
                " Tbl_AMC_Billing as b   Where a.T_AMCContractNumber ='" & strSelName & "' " & _
                " And a.n_recordid = b.n_recordid   Order by b.N_BillingNo"
    
        Call doSqlSelect(strsql, adrsBill)
        If adrsBill.RecordCount > 0 Then
           If adrsBill("N_AMCContractValue") <> "" Then txtContractVal = adrsBill("N_AMCContractValue")
           If adrsBill("N_BillAmount") <> "" Then txtBilledVal = adrsBill("N_BillAmount")
           If adrsBill("N_BillType") <> "" Then txtPaymentMode = adrsBill("N_BillType")
            
           For iLoop = 1 To adrsBill.RecordCount
               With msfCntDtls
                    .Rows = .Rows + 1
                    If adrsBill("N_BillingNo") <> "" Then .TextMatrix(iLoop, 0) = adrsBill("N_BillingNo")
                    If adrsBill("D_From") <> "" Then .TextMatrix(iLoop, 1) = Format(adrsBill("D_From"), glblDateFormat)
                    If adrsBill("D_To") <> "" Then .TextMatrix(iLoop, 2) = Format(adrsBill("D_To"), glblDateFormat)
                    If adrsBill("D_DueDate") <> "" Then .TextMatrix(iLoop, 3) = Format(adrsBill("D_DueDate"), glblDateFormat)
                    If adrsBill("N_Amount") <> "" Then .TextMatrix(iLoop, 4) = adrsBill("N_Amount")
                    
                    adrsBill.MoveNext
               End With
           Next iLoop
        End If
        
        strsql = " Select  N_BillingNo,T_InvoiceNo,D_InvoiceDate,N_InvoiceAmount," & _
                " D_invstdate,D_invenddate,N_Paidamount,N_Balanceamount FROM  " & _
                " Pra_Billing Where T_ContractNumber ='" & strSelName & "' Order by N_BillingNo "
    
        Call doSqlSelect(strsql, adrsDtls)
        
        If adrsDtls.RecordCount > 0 Then
           adrsDtls.MoveFirst
           For iLoop = 1 To adrsDtls.RecordCount
               msfInvDtls.Rows = msfInvDtls.Rows + 1
               If adrsDtls("N_BillingNo") <> "" Then msfInvDtls.TextMatrix(iLoop, 0) = adrsDtls("N_BillingNo")
               If adrsDtls("T_InvoiceNo") <> "" Then msfInvDtls.TextMatrix(iLoop, 1) = adrsDtls("T_InvoiceNo")
               If adrsDtls("D_InvoiceDate") <> "" Then msfInvDtls.TextMatrix(iLoop, 2) = Format(adrsDtls("D_InvoiceDate"), glblDateFormat)
               If adrsDtls("N_InvoiceAmount") <> "" Then msfInvDtls.TextMatrix(iLoop, 3) = adrsDtls("N_InvoiceAmount")
               If adrsDtls("D_invstdate") <> "" Then msfInvDtls.TextMatrix(iLoop, 4) = Format(adrsDtls("D_invstdate"), glblDateFormat)
               If adrsDtls("D_invenddate") <> "" Then msfInvDtls.TextMatrix(iLoop, 5) = Format(adrsDtls("D_invenddate"), glblDateFormat)
               If adrsDtls("N_Balanceamount") <> "" Then msfInvDtls.TextMatrix(iLoop, 6) = adrsDtls("N_Balanceamount")
               adrsDtls.MoveNext
           Next iLoop
        End If
    End If
    
End Function


Private Sub imgHelpCustomer_Click()
    Call doSelCustomer
End Sub

Private Sub lstCustomer_DblClick()
    If lstCustomer.SelectedItem Is Nothing Then Exit Sub
        
    txtCustomerName = lstCustomer.SelectedItem
    txtdept = lstCustomer.SelectedItem.SubItems(1)
    txtarea = lstCustomer.SelectedItem.SubItems(2)
    
    lblCustName.Tag = lstCustomer.SelectedItem.SubItems(3)
    lblDept.Tag = lstCustomer.SelectedItem.SubItems(4)
    lblArea.Tag = lstCustomer.SelectedItem.SubItems(5)
    
    Call doClearCntrl
    msfCntDtls.Rows = 1

End Sub

Private Function doClearCntrl()
    txtContractNo = ""
    txtContractVal = ""
    txtBilledVal = ""
    txtPaymentMode = ""
    txtInstallNo = ""
    txtInvoiceVal = ""
End Function

Private Sub msfCntDtls_DblClick()
Dim iLoop As Integer
Dim dblAmt As Double
    
    If msfInvDtls.Rows > 1 Then
       For iLoop = 1 To msfInvDtls.Rows - 1
           If Val(msfCntDtls.TextMatrix(msfCntDtls.Row, 0)) = Val(msfInvDtls.TextMatrix(iLoop, 0)) Then
              dblAmt = dblAmt + Val(msfInvDtls.TextMatrix(iLoop, 3))
           End If
       Next iLoop
    End If
    If msfCntDtls.Row > 0 Then
       If dblAmt = Val(msfCntDtls.TextMatrix(msfCntDtls.Row, 4)) Then
          txtInstallNo = ""
          txtInvoiceVal = ""
          txtFromDate = ""
          txtTodate = ""
          lblInstallValue.Tag = ""
          Call doMsgDisplay("ASSL9999", "Invoice Already generated")
          Exit Sub
       Else
          txtInstallNo = msfCntDtls.TextMatrix(msfCntDtls.Row, 0)
          txtInvoiceVal = Val(msfCntDtls.TextMatrix(msfCntDtls.Row, 4)) - dblAmt
          txtFromDate = msfCntDtls.TextMatrix(msfCntDtls.Row, 1)
          txtTodate = msfCntDtls.TextMatrix(msfCntDtls.Row, 2)
          lblInstallValue.Tag = Val(msfCntDtls.TextMatrix(msfCntDtls.Row, 4)) - dblAmt
       End If
    End If

End Sub

Private Sub txtArea_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtBilledVal_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtContractNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtContractVal_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustomerName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtDept_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtFromDate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtInstallNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtInvNo_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtInvoiceVal_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtInvoiceVal_KeyPress(KeyAscii As Integer)
    Call doNumControl(KeyAscii, txtInvoiceVal)
End Sub

Private Sub txtPaymentMode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

''Private Sub txtContractNo_KeyPress(KeyAscii As Integer)
''    msfCntDtls.Rows = 1
''End Sub
''
''Private Sub txtContractNo_Validate(Cancel As Boolean)
''    If Trim(txtContractNo) <> "" Then Call doSelContract(False)
''End Sub

Private Sub txtsearch_Change()
    Call doSelCustomer
End Sub

Private Sub txtTodate_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub
