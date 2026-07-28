VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmActive 
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   7320
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   11835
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
   ScaleHeight     =   7320
   ScaleWidth      =   11835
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
      TabIndex        =   9
      Top             =   0
      Width           =   12255
      Begin VB.CommandButton cmdCancel 
         Appearance      =   0  'Flat
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   300
         Left            =   10560
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   6720
         Width           =   1000
      End
      Begin VB.CommandButton cmdOk 
         Caption         =   "Ok"
         Height          =   300
         Left            =   9480
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   6720
         Width           =   1000
      End
      Begin TabDlg.SSTab SSTab1 
         Height          =   6135
         Left            =   240
         TabIndex        =   10
         Top             =   480
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   10821
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         TabCaption(0)   =   "Customer Details"
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "lblCaptionCustomer(2)"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "Shape4"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "Shape2"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "Label6"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "lblCaptionCustomer(1)"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "lblCaptionCustomer(0)"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "lblCaptionCustomer(15)"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "imgHelpManage"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "lstCustomer"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "optService"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "optWarranty"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "txtdept"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "txtarea"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).Control(13)=   "txtCustomerName"
         Tab(0).Control(13).Enabled=   0   'False
         Tab(0).Control(14)=   "txtcustsearch"
         Tab(0).Control(14).Enabled=   0   'False
         Tab(0).ControlCount=   15
         TabCaption(1)   =   "Machine Details"
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "fraEntryDtl"
         Tab(1).Control(1)=   "Shape3"
         Tab(1).ControlCount=   2
         Begin VB.TextBox txtcustsearch 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   7200
            MaxLength       =   50
            TabIndex        =   5
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   480
            Width           =   3840
         End
         Begin VB.TextBox txtCustomerName 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1800
            MaxLength       =   50
            TabIndex        =   2
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   900
            Width           =   3840
         End
         Begin VB.TextBox txtarea 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1800
            MaxLength       =   50
            TabIndex        =   3
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   1215
            Width           =   4080
         End
         Begin VB.TextBox txtdept 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   1800
            MaxLength       =   50
            TabIndex        =   4
            Tag             =   "Customer Name"
            ToolTipText     =   "Maximum Length 50"
            Top             =   1515
            Width           =   4080
         End
         Begin VB.Frame fraEntryDtl 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   5535
            Left            =   -74760
            TabIndex        =   11
            Top             =   480
            Width           =   10815
            Begin VB.CheckBox ChkAll 
               Caption         =   "All"
               Height          =   255
               Left            =   600
               TabIndex        =   22
               Top             =   240
               Width           =   975
            End
            Begin MSComctlLib.ListView lstactive 
               Height          =   4695
               Left            =   120
               TabIndex        =   21
               Top             =   600
               Width           =   10575
               _ExtentX        =   18653
               _ExtentY        =   8281
               View            =   3
               LabelWrap       =   -1  'True
               HideSelection   =   -1  'True
               Checkboxes      =   -1  'True
               FullRowSelect   =   -1  'True
               GridLines       =   -1  'True
               _Version        =   393217
               ForeColor       =   -2147483640
               BackColor       =   -2147483643
               BorderStyle     =   1
               Appearance      =   0
               NumItems        =   15
               BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  Text            =   "Cancelation"
                  Object.Width           =   1058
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
                  Text            =   "Config. No."
                  Object.Width           =   0
               EndProperty
               BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   4
                  Text            =   "Ins. Date"
                  Object.Width           =   2540
               EndProperty
               BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   5
                  Text            =   "Make"
                  Object.Width           =   1764
               EndProperty
               BeginProperty ColumnHeader(7) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   6
                  Text            =   "Model"
                  Object.Width           =   2646
               EndProperty
               BeginProperty ColumnHeader(8) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   7
                  Text            =   "Config"
                  Object.Width           =   3528
               EndProperty
               BeginProperty ColumnHeader(9) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   8
                  Text            =   "Originating Area"
                  Object.Width           =   3175
               EndProperty
               BeginProperty ColumnHeader(10) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   9
                  Text            =   "Supporting Area"
                  Object.Width           =   3175
               EndProperty
               BeginProperty ColumnHeader(11) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   10
                  Text            =   "Customer Address"
                  Object.Width           =   0
               EndProperty
               BeginProperty ColumnHeader(12) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   11
                  Text            =   "Inst. Area"
                  Object.Width           =   3175
               EndProperty
               BeginProperty ColumnHeader(13) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   12
                  Text            =   "Inst. Dept"
                  Object.Width           =   2117
               EndProperty
               BeginProperty ColumnHeader(14) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   13
                  Text            =   "Warranty St. Date"
                  Object.Width           =   2469
               EndProperty
               BeginProperty ColumnHeader(15) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
                  SubItemIndex    =   14
                  Text            =   "Warranty End. Date"
                  Object.Width           =   2469
               EndProperty
            End
            Begin VB.Shape Shape9 
               BorderColor     =   &H00008000&
               BorderWidth     =   2
               Height          =   5265
               Left            =   0
               Top             =   120
               Width           =   10815
            End
         End
         Begin VB.OptionButton optWarranty 
            Caption         =   "Warranty"
            Height          =   195
            Left            =   1920
            TabIndex        =   0
            Top             =   540
            Value           =   -1  'True
            Width           =   1095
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
         Begin MSComctlLib.ListView lstCustomer 
            Height          =   5055
            Left            =   6120
            TabIndex        =   6
            Top             =   840
            Width           =   4935
            _ExtentX        =   8705
            _ExtentY        =   8916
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
               Object.Width           =   3351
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
               Text            =   "Areacode"
               Object.Width           =   0
            EndProperty
            BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
               SubItemIndex    =   5
               Text            =   "Deptcode"
               Object.Width           =   0
            EndProperty
         End
         Begin VB.Image imgHelpManage 
            Appearance      =   0  'Flat
            BorderStyle     =   1  'Fixed Single
            Height          =   285
            Left            =   5625
            Stretch         =   -1  'True
            Top             =   900
            Width           =   255
         End
         Begin VB.Label lblCaptionCustomer 
            AutoSize        =   -1  'True
            Caption         =   "Customer Name"
            ForeColor       =   &H80000007&
            Height          =   195
            Index           =   15
            Left            =   240
            TabIndex        =   16
            Top             =   930
            Width           =   1395
         End
         Begin VB.Label lblCaptionCustomer 
            AutoSize        =   -1  'True
            Caption         =   "Dept. / Branch"
            ForeColor       =   &H80000007&
            Height          =   195
            Index           =   0
            Left            =   240
            TabIndex        =   15
            Top             =   1260
            Width           =   1260
         End
         Begin VB.Label lblCaptionCustomer 
            AutoSize        =   -1  'True
            Caption         =   "Area Name"
            ForeColor       =   &H80000007&
            Height          =   195
            Index           =   1
            Left            =   240
            TabIndex        =   14
            Top             =   1560
            Width           =   960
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
            TabIndex        =   13
            Top             =   525
            Width           =   945
         End
         Begin VB.Shape Shape3 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   5625
            Left            =   -74880
            Top             =   420
            Width           =   11055
         End
         Begin VB.Shape Shape2 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   5625
            Left            =   120
            Top             =   360
            Width           =   11055
         End
         Begin VB.Shape Shape4 
            BorderColor     =   &H00008000&
            BorderWidth     =   2
            Height          =   345
            Left            =   1800
            Top             =   480
            Width           =   1335
         End
         Begin VB.Label lblCaptionCustomer 
            AutoSize        =   -1  'True
            Caption         =   "Type"
            ForeColor       =   &H80000007&
            Height          =   195
            Index           =   2
            Left            =   240
            TabIndex        =   12
            Top             =   540
            Width           =   420
         End
      End
      Begin VB.Label lblCust 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000004&
         Caption         =   "Passive To Active"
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
         Left            =   4740
         TabIndex        =   20
         Top             =   180
         Width           =   1755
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
      Begin VB.Label lblCustomer 
         AutoSize        =   -1  'True
         Caption         =   "Enquiry ID"
         Height          =   195
         Index           =   0
         Left            =   2880
         TabIndex        =   18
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
         TabIndex        =   17
         Top             =   6720
         Width           =   105
      End
      Begin VB.Shape Shape1 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   7000
         Left            =   120
         Top             =   120
         Width           =   11535
      End
   End
End
Attribute VB_Name = "frmActive"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'Date Started :14/12/2002
'Programmer:V.Bhuvaneshwaran
Option Explicit
Sub dopassive2active()
Dim strsql As String
Dim itmlist As ListItem
Dim introw As Integer
Dim adrstocancel As New ADODB.Recordset
If Len(Trim(txtCustomerName)) > 0 Then
If optWarranty.Value = True Then
   strsql = "SELECT a.T_ICNo, a.N_recordid, b.N_ICConfigNo, a.D_InstallDate, f.t_vendorname, f.T_machinemodelname, b.T_ConfigDetails, b.T_OriginatingAName, b.t_SupportingANAme, b.T_Address, d.t_areaname,  b.D_WarrantyStDate, b.D_WarrantyEndDate " _
        & " FROM tbl_installation AS a, TBL_installation_oldconfiguration AS B, tbl_custname AS C, tbl_custarea AS D, Tbl_machine_model AS f" _
        & " WHERE A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And b.t_areacode=d.t_areacode And f.n_recordid=b.T_machinemodel And b.t_conflag='CAN' and " _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "' and a.t_areacode='" & Trim(txtarea.Tag) & "' and a.t_deptcode='" & Trim(txtdept.Tag) & "'" _
        & " Union all SELECT a.T_ICNo, a.N_recordid, b.N_ICConfigNo, a.D_InstallDate, e.t_vendorname, e.T_machinemodelname, b.T_ConfigDetails, b.T_OriginatingAName, b.t_SupportingANAme, b.T_Address, '', b.D_WarrantyStDate, b.D_WarrantyEndDate " _
        & " FROM tbl_installation AS a, TBL_installation_oldconfiguration AS B, tbl_custname AS C,Tbl_machine_model AS e" _
        & " WHERE A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And (b.t_areacode is null or b.t_areacode='')  And e.n_recordid=b.T_machinemodel And b.t_conflag='CAN' and" _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "' and a.t_areacode='" & Trim(txtarea.Tag) & "' and a.t_deptcode='" & Trim(txtdept.Tag) & "'"
ElseIf optService.Value = True Then
   strsql = "SELECT a.T_AMCContractNumber, a.N_recordid, b.N_AmcConfigSNo, a.D_AMCContractDate, f.t_vendorname, f.T_machinemodelname, b.T_Configuration, b.T_OriginatingAName, b.t_SupportingANAme, b.T_custaddr, d.t_areaname, a.D_AMCStartDate, a.D_AMCExpiryDate " _
        & " FROM tbl_amc_header AS a, TBL_amc_detail AS B, tbl_custname AS C, tbl_custarea AS D, Tbl_machine_model AS f" _
        & " WHERE A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And b.t_areacode=d.t_areacode  And f.n_recordid=b.T_machinemodel And b.t_conflag='CAN' and" _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "' and a.t_areacode='" & Trim(txtarea.Tag) & "' and a.t_deptcode='" & Trim(txtdept.Tag) & "'" _
        & " Union all SELECT a.T_AMCContractNumber, a.N_recordid, b.N_AmcConfigSNo, a.D_AMCContractDate, '', '', b.T_Configuration, b.T_OriginatingAName, b.t_SupportingANAme, b.T_custaddr, d.t_areaname,  a.D_AMCStartDate, a.D_AMCExpiryDate " _
        & " FROM tbl_amc_header AS a, TBL_amc_detail AS B, tbl_custname AS C, tbl_custarea AS D" _
        & " WHERE A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And b.t_areacode=d.t_areacode And (b.T_machinemodel is null or b.T_machinemodel='')  And b.t_conflag='CAN' and " _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "' and a.t_areacode='" & Trim(txtarea.Tag) & "' and a.t_deptcode='" & Trim(txtdept.Tag) & "'" _
        & " Union all SELECT a.T_AMCContractNumber, a.N_recordid, b.N_AmcConfigSNo, a.D_AMCContractDate, e.t_vendorname, e.T_machinemodelname, b.T_Configuration, b.T_OriginatingAName, b.t_SupportingANAme, b.T_custaddr, '', a.D_AMCStartDate, a.D_AMCExpiryDate " _
        & " FROM tbl_amc_header AS a, TBL_amc_detail AS B, tbl_custname AS C, Tbl_machine_model AS e" _
        & " WHERE A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And (b.t_areacode is null or b.t_areacode='') And e.n_recordid=b.T_machinemodel And b.t_conflag='CAN' and " _
        & " a.t_custcode='" & Trim(txtCustomerName.Tag) & "' and a.t_areacode='" & Trim(txtarea.Tag) & "' and a.t_deptcode='" & Trim(txtdept.Tag) & "'" _
        & " Union all SELECT a.T_AMCContractNumber, a.N_recordid, b.N_AmcConfigSNo, a.D_AMCContractDate, '', '', b.T_Configuration, b.T_OriginatingAName, b.t_SupportingANAme, b.T_custaddr, '', a.D_AMCStartDate, a.D_AMCExpiryDate " _
        & " FROM tbl_amc_header AS a, TBL_amc_detail AS B, tbl_custname AS C" _
        & " WHERE A.N_RECORDID=B.N_RECORDID And a.T_CustCode=C.T_custcode And (b.t_areacode is null or b.t_areacode='') And (b.T_machinemodel is null or b.T_machinemodel='') And b.t_conflag='CAN' and " _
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
            If Not IsNull(Trim(adrstocancel!T_ICNO)) Then
                itmlist.SubItems(1) = Trim(adrstocancel!T_ICNO)
            Else
                itmlist.SubItems(1) = ""
            End If
         ElseIf optService.Value = True Then
            If Not IsNull(Trim(adrstocancel!T_AMCContractNumber)) Then
                itmlist.SubItems(1) = Trim(adrstocancel!T_AMCContractNumber)
            Else
                itmlist.SubItems(1) = ""
            End If
         End If
         itmlist.SubItems(2) = Trim(adrstocancel!n_recordid)
         If optWarranty.Value = True Then
            itmlist.SubItems(3) = Trim(adrstocancel!n_icconfigno)
            itmlist.SubItems(4) = Format(adrstocancel!d_installdate, glblDateFormat)
            itmlist.SubItems(7) = Trim(adrstocancel!T_ConfigDetails)
            itmlist.SubItems(10) = Trim(adrstocancel!T_Address)
            itmlist.SubItems(13) = Format(adrstocancel!D_WarrantyStDate, glblDateFormat)
            itmlist.SubItems(14) = Format(adrstocancel!D_WarrantyEndDate, glblDateFormat)
         ElseIf optService.Value = True Then
            itmlist.SubItems(3) = Trim(adrstocancel!N_AmcConfigSNo)
            itmlist.SubItems(4) = Format(adrstocancel!D_AMCContractDate, glblDateFormat)
            itmlist.SubItems(7) = Trim(adrstocancel!T_Configuration)
            itmlist.SubItems(10) = Trim(adrstocancel!T_custaddr)
            itmlist.SubItems(13) = Format(adrstocancel!D_amcstartdate, glblDateFormat)
            itmlist.SubItems(14) = Format(adrstocancel!D_amcexpirydate, glblDateFormat)
         End If
         itmlist.SubItems(5) = Trim(adrstocancel!T_vendorname)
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
         adrstocancel.MoveNext
      Loop
      'msfEntryDtl.Rows = msfEntryDtl.Rows - 1
   Else
      Call doMsgDisplay("ASSL2007")
   End If
'Else
'   Call doMsgDisplay("ASSL9999", "Select the Customer")
'   Exit Sub
End If
End Sub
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

Private Function doSelCustomer(strpass As String)
Dim strsql As String
Dim adrscustlist As New ADODB.Recordset
Dim itmlist As ListItem
lstCustomer.ListItems.Clear
If optWarranty.Value = True Then
   strsql = "SELECT DISTINCT a.t_custcode as custcode,c.t_custname as custname, a.t_areacode as areacode,d.T_AreaName as areaname, a.t_deptcode as deptcode,e.t_deptname as deptname FROM tbl_installation AS a,tbl_installation_oldconfiguration b,tbl_custname AS c," _
        & " tbl_custarea AS d, tbl_custdept AS e WHERE a.n_recordid=b.n_recordid and a.T_CustCode=c.T_custcode and a.t_areacode=d.t_areacode " _
        & " and a.t_deptcode=e.t_deptcode and b.t_conflag='CAN'" + strpass
ElseIf optService.Value = True Then
   strsql = "SELECT DISTINCT a.t_custcode as custcode,c.t_custname as custname, a.t_areacode as areacode,d.T_AreaName as areaname, a.t_deptcode as deptcode,e.t_deptname as deptname FROM tbl_amc_header AS a,tbl_amc_detail b,tbl_custname AS c," _
        & " tbl_custarea AS d, tbl_custdept AS e WHERE a.n_recordid=b.n_recordid and a.T_CustCode=c.T_custcode and a.t_areacode=d.t_areacode " _
        & " and a.t_deptcode=e.t_deptcode and  b.t_conflag='CAN'" + strpass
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
   lstactive.ColumnHeaders.Item(5) = "Ins.Date"
   lstactive.ColumnHeaders.Item(14) = "Warranty St. Date"
   lstactive.ColumnHeaders.Item(15) = "Warranty End Date"

ElseIf optService.Value = True Then
   lstactive.ColumnHeaders.Item(2) = "Cont.No"
   lstactive.ColumnHeaders.Item(5) = "Cont.Date"
   lstactive.ColumnHeaders.Item(14) = "AMC St. Date"
   lstactive.ColumnHeaders.Item(15) = "AMC End Date"
End If
End Sub

'Private Sub chkCancel_Click()
'If chkCancel.Visible = True And chkCancel.Value = 1 Then
'   msfEntryDtl.TextMatrix(msfEntryDtl.Row, 0) = "Y"
'Else
'   msfEntryDtl.TextMatrix(msfEntryDtl.Row, 0) = ""
'End If
'End Sub
'
Private Sub cmdActive_Click()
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
Dim strtemp As String
Dim introw As Integer
If lstactive.ListItems.count > 0 Then
   strtemp = "N"
   For introw = 1 To lstactive.ListItems.count
      If lstactive.ListItems(introw).Checked = True Then
         strtemp = "Y"
         If optWarranty.Value = True Then
            strsql = "update tbl_installation_oldconfiguration set t_conflag='N',d_condate=NULL,T_Cancel_Reason_Code=NULL where n_recordid=" & Trim(lstactive.ListItems(introw).ListSubItems(2)) & " and N_ICConfigNo=" & lstactive.ListItems(introw).ListSubItems(3) & ""
         ElseIf optService.Value = True Then
            strsql = "update tbl_amc_detail set t_conflag='N',d_condate=NULL,T_Cancel_Reason_Code=NULL where n_recordid=" & Trim(lstactive.ListItems(introw).ListSubItems(2)) & " and N_AmcConfigSNo=" & lstactive.ListItems(introw).ListSubItems(3) & ""
         End If
         Call doSqlUpdate(strsql)
      End If
   Next introw

   If strtemp = "N" Then
      Call doMsgDisplay("ASSL9999", "Select the Record to be Converted")
      Exit Sub
   Else
         Call doclearform
         lstactive.ListItems.Clear
         SSTab1.Tab = 0
         Call doMsgDisplay("ASSL2015", "Updated")
   End If
Else
   Call doMsgDisplay("ASSL2007")
   Exit Sub
End If
End Sub
Private Sub Form_Load()
Call doFormSettings(Me)
Call doGridSet
SSTab1.Tab = 0
End Sub


Private Sub imgHelpManage_Click()
    Call doSelCustomer("")
End Sub

Private Sub lstCustomer_Click()
If lstCustomer.ListItems.count > 0 Then
    txtCustomerName = Trim(lstCustomer.SelectedItem)
    txtCustomerName.Tag = Trim(lstCustomer.SelectedItem.ListSubItems(3))
    txtarea = Trim(lstCustomer.SelectedItem.ListSubItems(1))
    txtarea.Tag = Trim(lstCustomer.SelectedItem.ListSubItems(4))
    txtdept = Trim(lstCustomer.SelectedItem.ListSubItems(2))
    txtdept.Tag = Trim(lstCustomer.SelectedItem.ListSubItems(5))
    lstactive.ListItems.Clear
    If Len(Trim(txtCustomerName)) > 0 Then
        Call doGridSet
        Call dopassive2active
    End If
End If
End Sub

'Private Sub msfEntryDtl_Click()
'If msfEntryDtl.Row > 0 Then
'    If msfEntryDtl.Col = 0 Then
'       chkCancel.Visible = True
'       chkCancel.Top = msfEntryDtl.Top + msfEntryDtl.CellTop
'       chkCancel.Height = msfEntryDtl.CellHeight
'       chkCancel.Width = msfEntryDtl.CellWidth
'       chkCancel.Left = msfEntryDtl.Left + msfEntryDtl.CellLeft
'       chkCancel.Value = 0
'       If chkCancel.Enabled = True And chkCancel.Visible = True Then chkCancel.SetFocus
'    Else
'       chkCancel.Visible = False
'    End If
'End If
'End Sub

Private Sub optService_Click()
Call doclearform
End Sub

Private Sub optWarranty_Click()
Call doclearform
End Sub
Private Sub txtcustsearch_Change()
Call doSelCustomer(" and c.t_custname like '" & Trim(txtcustsearch) & "%'")
End Sub

Private Sub txtcustsearch_KeyDown(KeyCode As Integer, Shift As Integer)
Call doCtrlKdn(KeyCode, Shift)
End Sub


