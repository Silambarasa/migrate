VERSION 5.00
Begin VB.Form frm_budget 
   BorderStyle     =   0  'None
   ClientHeight    =   9945
   ClientLeft      =   5805
   ClientTop       =   3735
   ClientWidth     =   15000
   LinkTopic       =   "Form1"
   Moveable        =   0   'False
   ScaleHeight     =   2342.756
   ScaleMode       =   0  'User
   ScaleWidth      =   7575.759
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame4 
      Height          =   3135
      Left            =   1080
      TabIndex        =   58
      Top             =   7320
      Visible         =   0   'False
      Width           =   13575
      Begin VB.TextBox txt_psafl_jfn 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3240
         MaxLength       =   200
         TabIndex        =   29
         Top             =   2640
         Width           =   10215
      End
      Begin VB.TextBox txt_psafl_mgn 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2520
         MaxLength       =   2
         TabIndex        =   28
         Top             =   2640
         Width           =   495
      End
      Begin VB.TextBox Text16 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   1680
         TabIndex        =   74
         Text            =   "<30 %"
         Top             =   2640
         Width           =   615
      End
      Begin VB.TextBox txt_psoem_jfn 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3240
         MaxLength       =   200
         TabIndex        =   27
         Top             =   2280
         Width           =   10215
      End
      Begin VB.TextBox txt_psoem_mgn 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2520
         MaxLength       =   2
         TabIndex        =   26
         Top             =   2280
         Width           =   495
      End
      Begin VB.TextBox Text13 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   1680
         TabIndex        =   72
         Text            =   "<50%"
         Top             =   2280
         Width           =   615
      End
      Begin VB.TextBox txt_mps_jfn 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3240
         MaxLength       =   200
         TabIndex        =   25
         Top             =   1920
         Width           =   10215
      End
      Begin VB.TextBox txt_mps_mgn 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2520
         MaxLength       =   2
         TabIndex        =   24
         Top             =   1920
         Width           =   495
      End
      Begin VB.TextBox Text10 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   1680
         TabIndex        =   70
         Text            =   "<25%"
         Top             =   1920
         Width           =   615
      End
      Begin VB.TextBox txt_b2bafl_jfn 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3240
         MaxLength       =   200
         TabIndex        =   23
         Top             =   1560
         Width           =   10215
      End
      Begin VB.TextBox txt_b2bafl_mgn 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2520
         MaxLength       =   2
         TabIndex        =   22
         Top             =   1560
         Width           =   495
      End
      Begin VB.TextBox Text7 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   1680
         TabIndex        =   68
         Text            =   "<30%"
         Top             =   1560
         Width           =   615
      End
      Begin VB.TextBox txt_amc_jfn 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3240
         MaxLength       =   200
         TabIndex        =   19
         Top             =   840
         Width           =   10215
      End
      Begin VB.TextBox txt_amc_mgn 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2520
         MaxLength       =   2
         TabIndex        =   18
         Top             =   840
         Width           =   495
      End
      Begin VB.TextBox txt_amc_gl 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   1680
         TabIndex        =   62
         Text            =   "<35%"
         Top             =   840
         Width           =   615
      End
      Begin VB.TextBox txt_b2boem_jfn 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3240
         MaxLength       =   200
         TabIndex        =   21
         Top             =   1200
         Width           =   10215
      End
      Begin VB.TextBox txt_b2boem_mgn 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2520
         MaxLength       =   2
         TabIndex        =   20
         Top             =   1200
         Width           =   495
      End
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   1680
         TabIndex        =   60
         Text            =   "<20%"
         Top             =   1200
         Width           =   615
      End
      Begin VB.Label Label30 
         Caption         =   "PS ISL Delivery"
         Height          =   195
         Left            =   120
         TabIndex        =   73
         Top             =   2640
         Width           =   1845
      End
      Begin VB.Label Label29 
         Caption         =   "PS OEM Delivery"
         Height          =   195
         Left            =   120
         TabIndex        =   71
         Top             =   2280
         Width           =   1965
      End
      Begin VB.Label Label28 
         Caption         =   "MPS"
         Height          =   195
         Left            =   120
         TabIndex        =   69
         Top             =   1920
         Width           =   1845
      End
      Begin VB.Label Label27 
         Caption         =   "B2B ISL Delivery"
         Height          =   195
         Left            =   120
         TabIndex        =   67
         Top             =   1560
         Width           =   1965
      End
      Begin VB.Label Label26 
         Caption         =   "Justification"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   4080
         TabIndex        =   66
         Top             =   360
         Width           =   2925
      End
      Begin VB.Label Label25 
         Alignment       =   2  'Center
         Caption         =   "Margin %"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Left            =   2400
         TabIndex        =   65
         Top             =   240
         Width           =   765
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label24 
         Caption         =   "Guide Line"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Left            =   1680
         TabIndex        =   64
         Top             =   240
         Width           =   645
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label23 
         Caption         =   "Type"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   120
         TabIndex        =   63
         Top             =   240
         Width           =   885
      End
      Begin VB.Label Label22 
         Caption         =   "AMC/FMS"
         Height          =   195
         Left            =   120
         TabIndex        =   61
         Top             =   840
         Width           =   885
      End
      Begin VB.Label Label21 
         Caption         =   "B2B OEM Delivery"
         Height          =   195
         Left            =   120
         TabIndex        =   59
         Top             =   1200
         Width           =   1845
      End
   End
   Begin VB.TextBox txt_spare_cost 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   4440
      TabIndex        =   2
      Top             =   1800
      Width           =   1335
   End
   Begin VB.TextBox txt_del_mgmnt 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   9240
      TabIndex        =   30
      Top             =   8040
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox txt_otherexp 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   9720
      TabIndex        =   10
      Top             =   1800
      Width           =   1335
   End
   Begin VB.TextBox txt_convey 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   9720
      TabIndex        =   9
      Top             =   1320
      Width           =   1335
   End
   Begin VB.TextBox txt_b2b_cost 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   4440
      TabIndex        =   4
      Top             =   2760
      Width           =   1335
   End
   Begin VB.TextBox txt_shared_res_cost 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   9720
      TabIndex        =   8
      Top             =   840
      Width           =   1335
   End
   Begin VB.TextBox txt_site_cost 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   4440
      TabIndex        =   3
      Top             =   2280
      Width           =   1335
   End
   Begin VB.TextBox txt_res_cost 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   4440
      TabIndex        =   5
      Top             =   1320
      Width           =   1335
   End
   Begin VB.TextBox txt_nonre_oncall 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   4440
      TabIndex        =   6
      Top             =   3240
      Width           =   1335
   End
   Begin VB.CommandButton cmdcancel 
      Caption         =   "Close Window"
      Height          =   375
      Left            =   6360
      TabIndex        =   32
      Top             =   6000
      Width           =   1335
   End
   Begin VB.CommandButton cmdupd 
      Caption         =   "Update"
      Height          =   375
      Left            =   4680
      TabIndex        =   31
      Top             =   6000
      Width           =   1335
   End
   Begin VB.TextBox txt_res_cnt 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   4440
      TabIndex        =   1
      Top             =   840
      Width           =   495
   End
   Begin VB.Frame Frame1 
      Height          =   5055
      Left            =   1080
      TabIndex        =   33
      Top             =   600
      Width           =   10455
      Begin VB.TextBox b_hrs 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3360
         TabIndex        =   75
         Top             =   3120
         Width           =   1335
      End
      Begin VB.Frame Frame3 
         Caption         =   "Frame3"
         Height          =   15
         Left            =   0
         TabIndex        =   57
         Top             =   5040
         Width           =   10215
      End
      Begin VB.Frame Frame2 
         Caption         =   "Frame2"
         Height          =   5415
         Left            =   5280
         TabIndex        =   56
         Top             =   0
         Width           =   15
      End
      Begin VB.TextBox txt_gm 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   3360
         TabIndex        =   7
         Top             =   4680
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txt_lc 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   6000
         TabIndex        =   53
         Top             =   6360
         Visible         =   0   'False
         Width           =   2295
      End
      Begin VB.TextBox txt_penalty 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   6000
         TabIndex        =   51
         Top             =   6000
         Visible         =   0   'False
         Width           =   2295
      End
      Begin VB.TextBox txt_admin 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3600
         TabIndex        =   13
         Top             =   3840
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.TextBox txt_commu 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   8640
         TabIndex        =   12
         Top             =   2280
         Width           =   1335
      End
      Begin VB.TextBox txt_acco 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   8640
         TabIndex        =   11
         Top             =   1800
         Width           =   1335
      End
      Begin VB.TextBox txt_cur_margin 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   8640
         Locked          =   -1  'True
         TabIndex        =   17
         Tag             =   "Customer Name"
         ToolTipText     =   "Maximum Length 50"
         Top             =   3720
         Width           =   1320
      End
      Begin VB.TextBox txt_bud_mrgn 
         Appearance      =   0  'Flat
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   1
         EndProperty
         Enabled         =   0   'False
         Height          =   285
         Left            =   8640
         Locked          =   -1  'True
         TabIndex        =   16
         Tag             =   "Customer Name"
         ToolTipText     =   "Maximum Length 50"
         Top             =   4200
         Width           =   720
      End
      Begin VB.TextBox txt_del_mgmnt_cost 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   8640
         TabIndex        =   14
         Top             =   2760
         Width           =   1335
      End
      Begin VB.TextBox txt_fincost 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   8640
         TabIndex        =   15
         Top             =   3240
         Width           =   1335
      End
      Begin VB.Label Label31 
         AutoSize        =   -1  'True
         Caption         =   "Budgeted Man Hrs"
         Height          =   195
         Left            =   240
         TabIndex        =   76
         Top             =   3240
         Width           =   2715
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label20 
         Caption         =   "Gross Margin %"
         Height          =   195
         Left            =   240
         TabIndex        =   55
         Top             =   4800
         Visible         =   0   'False
         Width           =   1845
      End
      Begin VB.Label Label19 
         Caption         =   "LC Charge"
         Height          =   195
         Left            =   5520
         TabIndex        =   54
         Top             =   6360
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.Label Label18 
         Caption         =   "Penalty"
         Height          =   195
         Left            =   5520
         TabIndex        =   52
         Top             =   6000
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.Label Label17 
         Caption         =   "Administrative Overheads"
         Height          =   195
         Left            =   480
         TabIndex        =   50
         Top             =   3840
         Visible         =   0   'False
         Width           =   2565
      End
      Begin VB.Label Label16 
         Caption         =   "Communication"
         Height          =   315
         Left            =   5520
         TabIndex        =   49
         Top             =   2280
         Width           =   1365
      End
      Begin VB.Label Label15 
         Caption         =   "Accommodation / Lodging"
         Height          =   195
         Left            =   5520
         TabIndex        =   48
         Top             =   1800
         Width           =   2685
      End
      Begin VB.Label Label14 
         Caption         =   "Expected Net Margin Value"
         Height          =   255
         Left            =   5520
         TabIndex        =   47
         Top             =   3720
         Width           =   2535
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label13 
         Caption         =   "Expected Net Margin %"
         Height          =   255
         Left            =   5520
         TabIndex        =   46
         Top             =   4200
         Width           =   2415
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label12 
         Caption         =   "Delivery Mgmt. Cost"
         Height          =   195
         Left            =   5520
         TabIndex        =   45
         Top             =   2760
         Width           =   1845
      End
      Begin VB.Label Label11 
         Caption         =   "Finance Cost"
         Height          =   195
         Left            =   5520
         TabIndex        =   44
         Top             =   3240
         Width           =   1125
      End
      Begin VB.Label Label8 
         Caption         =   "B2B Cost"
         Height          =   195
         Left            =   240
         TabIndex        =   40
         Top             =   2280
         Width           =   1125
      End
      Begin VB.Image imgHelpBudget 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   6600
         Stretch         =   -1  'True
         Top             =   6840
         Visible         =   0   'False
         Width           =   255
      End
      Begin VB.Label lbldelmgmt 
         Caption         =   "Delivery Mgmt. (%)"
         Height          =   195
         Left            =   6120
         TabIndex        =   43
         Top             =   7080
         Visible         =   0   'False
         Width           =   2445
      End
      Begin VB.Label Label10 
         Caption         =   "Logistics / Other Expenses if any"
         Height          =   195
         Left            =   5520
         TabIndex        =   42
         Top             =   1320
         Width           =   2925
      End
      Begin VB.Label Label9 
         Caption         =   "Conveyance / Travel Expenses"
         Height          =   435
         Left            =   5520
         TabIndex        =   41
         Top             =   840
         Width           =   2085
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "RE / Billable Count"
         Height          =   195
         Left            =   240
         TabIndex        =   39
         Top             =   360
         Width           =   1935
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "RE / Billable Cost"
         Height          =   195
         Left            =   240
         TabIndex        =   38
         Top             =   840
         Width           =   1245
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Spares Cost"
         Height          =   195
         Left            =   240
         TabIndex        =   37
         Top             =   1320
         Width           =   855
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "FE / Shared Billable Cost"
         Height          =   195
         Left            =   240
         TabIndex        =   36
         Top             =   2760
         Width           =   2715
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label6 
         Caption         =   "Back-end Technical Support Cost"
         Height          =   195
         Left            =   5520
         TabIndex        =   35
         Top             =   360
         Width           =   3315
      End
      Begin VB.Label Label7 
         Caption         =   "Site Stock Cost"
         Height          =   195
         Left            =   240
         TabIndex        =   34
         Top             =   1800
         Width           =   1125
      End
   End
   Begin VB.Shape Shape2 
      BorderColor     =   &H00008000&
      BorderWidth     =   2
      Height          =   9705
      Left            =   1080
      Top             =   120
      Visible         =   0   'False
      Width           =   13935
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Margin Details"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   360
      Left            =   5640
      TabIndex        =   0
      Top             =   240
      Width           =   1995
   End
End
Attribute VB_Name = "frm_budget"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False




Private Sub cmd_cancel_Click()

End Sub


Private Sub cmdupd_Click()

Dim strsql As String

Dim corr As New ADODB.Recordset
Dim corr1 As New ADODB.Recordset
Dim ahdsbudcost As New ADODB.Recordset
 If DivT = "22" Then
 If b_hrs = "" Then
 MsgBox "Please enter Budgeted Man Hrs"
 b_hrs.SetFocus
 Exit Sub
 End If
 End If

strsql = "select t_amccontractnumber from tbl_amc_header_ho where t_amccontractnumber='" & frmAMC.txtAmcContractNumber.Text & "'"
Call doSqlSelect(strsql, corr)
Dim cstrs As String
If corr.RecordCount = 0 Then
MsgBox "This Contract Number Not exist in CSMS database!", vbInformation, "HO-CSMS"
txt_cont.SetFocus
Exit Sub
Else
strsql = "select t_amccontractnumber from tbl_budget where t_amccontractnumber='" & frmAMC.txtAmcContractNumber.Text & "'"
Call doSqlSelect(strsql, corr1)

If corr1.RecordCount > 0 Then
'txt_fincost = seldt("t_fin_cost")
strsql = "update tbl_budget set t_res_cnt = " & IIf(Trim(Val(txt_res_cnt)) > 0, txt_res_cnt, 0) & ",t_res_cost = " & IIf(Trim(Val(txt_res_cost)) > 0, txt_res_cost, 0) & "," & _
"t_acco_cost =" & IIf(Trim(Val(txt_acco)) > 0, txt_acco, 0) & "," & _
"t_commu_cost =" & IIf(Trim(Val(txt_commu)) > 0, txt_commu, 0) & "," & _
"t_admin_cost =" & IIf(Trim(Val(txt_admin)) > 0, txt_admin, 0) & "," & _
"t_del_mgmt_cost =" & IIf(Trim(Val(txt_del_mgmnt_cost)) > 0, txt_del_mgmnt_cost, 0) & "," & _
"t_penalty_cost =" & IIf(Trim(Val(txt_penalty)) > 0, txt_penalty, 0) & "," & _
"t_lc_cost =" & IIf(Trim(Val(txt_lc)) > 0, txt_lc, 0) & "," & _
"t_gm_cost =" & IIf(Trim(Val(txt_gm)) > 0, txt_gm, 0) & "," & _
"n_budget_hrs =" & IIf(Trim(Val(b_hrs)) > 0, b_hrs, 0) & "," & _
"t_spare_cost =" & IIf(Trim(Val(txt_spare_cost)) > 0, txt_spare_cost, 0) & ",t_site_cost = " & IIf(Trim(Val(txt_site_cost)) > 0, txt_site_cost, 0) & ",t_non_re_cost = " & IIf(Trim(Val(txt_nonre_oncall)) > 0, txt_nonre_oncall, 0) & ",t_shared_cost = " & IIf(Trim(Val(txt_shared_res_cost)) > 0, txt_shared_res_cost, 0) & ",t_b2b_cost = " & IIf(Trim(Val(txt_b2b_cost)) > 0, txt_b2b_cost, 0) & " ,t_convey_cost = " & IIf(Trim(Val(txt_convey)) > 0, txt_convey, 0) & ",t_other_exp = " & IIf(Trim(Val(txt_otherexp)) > 0, txt_otherexp, 0) & ",t_del_mgmt='" & IIf(Trim(Len(lbldelmgmt.Tag)) > 0, lbldelmgmt.Tag, 0) & "',t_del_mgmt_per= " & IIf(Trim(Val(txt_del_mgmnt.Tag)) > 0, txt_del_mgmnt.Tag, 0) & ",t_fin_cost = " & IIf(Trim(Val(txt_fincost)) > 0, txt_fincost, 0) & " " & _
",d_updateddate = " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & _
",n_amc_mgn =" & IIf(Trim(Val(txt_amc_mgn)) > 0, txt_amc_mgn, 0) & "," & _
"t_amc_jfn ='" & txt_amc_jfn & "'," & _
"n_b2boem_mgn =" & IIf(Trim(Val(txt_b2boem_mgn)) > 0, txt_b2boem_mgn, 0) & "," & _
"t_b2boem_jfn ='" & txt_b2boem_jfn & "'," & _
"n_b2bafl_mgn =" & IIf(Trim(Val(txt_b2bafl_mgn)) > 0, txt_b2bafl_mgn, 0) & "," & _
"t_b2bafl_jfn ='" & txt_b2bafl_jfn & "'," & _
"n_mps_mgn =" & IIf(Trim(Val(txt_mps_mgn)) > 0, txt_mps_mgn, 0) & "," & _
"t_mps_jfn ='" & txt_mps_jfn & "'," & _
"n_psoem_mgn =" & IIf(Trim(Val(txt_psoem_mgn)) > 0, txt_psoem_mgn, 0) & "," & _
"t_psoem_jfn ='" & txt_psoem_jfn & "'," & _
"n_psafl_mgn =" & IIf(Trim(Val(txt_psafl_mgn)) > 0, txt_psafl_mgn, 0) & "," & _
"t_psafl_jfn ='" & txt_psafl_jfn & "'" & _
" where t_amccontractnumber = '" & frmAMC.txtAmcContractNumber.Text & "'"

Call doSqlUpdate(strsql)
',n_amc_mgn , t_amc_jfn, n_b2boem_mgn, t_b2boem_jfn, n_b2bafl_mgn, t_b2bafl_jfn, n_mps_mgn, t_mps_jfn, n_psoem_mgn, t_psoem_jfn, n_psafl_mgn, t_psafl_jfn
'," & Val(txt_amc_mgn) & ",'" & txt_amc_jfn & "'," & Val(txt_b2boem_mgn) & ",'" & txt_b2boem_jfn & "'," & Val(txt_b2bafl_mgn) & ",'" & txt_b2bafl_jfn & "'," & Val(txt_mps_mgn) & ",'" & txt_mps_jfn & "'," & Val(txt_psoem_mgn) & ",'" & txt_psoem_jfn & "'," & Val(txt_psafl_mgn) & ",'" & txt_psafl_jfn & "'
Else
strsql = "insert into tbl_budget(t_amccontractnumber,t_acco_cost,t_commu_cost,t_admin_cost,t_res_cnt,t_res_cost,t_spare_cost,t_site_cost,t_non_re_cost,t_shared_cost,t_b2b_cost,t_convey_cost,t_other_exp,t_del_mgmt,t_del_mgmt_per,t_fin_cost,t_del_mgmt_cost,t_lc_cost,t_penalty_cost,t_gm_cost,d_updateddate,n_budget_hrs) " & _
         "values('" & frmAMC.txtAmcContractNumber.Text & "','" & IIf(Trim(Val(txt_acco)) > 0, txt_acco, 0) & "'" & _
",'" & IIf(Trim(Val(txt_commu)) > 0, txt_commu, 0) & "','" & IIf(Trim(Val(txt_admin)) > 0, txt_admin, 0) & "', " & IIf(Trim(Val(txt_res_cnt)) > 0, txt_res_cnt, 0) & "," & IIf(Trim(Val(txt_res_cost)) > 0, txt_res_cost, 0) & "," & IIf(Trim(Val(txt_spare_cost)) > 0, txt_spare_cost, 0) & "," & IIf(Trim(Val(txt_site_cost)) > 0, txt_site_cost, 0) & "," & IIf(Trim(Val(txt_nonre_oncall)) > 0, txt_nonre_oncall, 0) & "," & IIf(Trim(Val(txt_shared_res_cost)) > 0, txt_shared_res_cost, 0) & "," & IIf(Trim(Val(txt_b2b_cost)) > 0, txt_b2b_cost, 0) & "," & IIf(Trim(Val(txt_convey)) > 0, txt_convey, 0) & "," & IIf(Trim(Val(txt_otherexp)) > 0, txt_otherexp, 0) & ",'" & IIf(Trim(Len(lbldelmgmt.Tag)) > 0, lbldelmgmt.Tag, 0) & "'," & IIf(Trim(Val(txt_del_mgmnt.Tag)) > 0, txt_del_mgmnt.Tag, 0) & "," & IIf(Trim(Val(txt_fincost)) > 0, txt_fincost, 0) & "," & IIf(Trim(Val(txt_del_mgmnt_cost)) > 0, txt_del_mgmnt_cost, 0) & "," & IIf(Trim(Val(txt_lc)) > 0, txt_lc, 0) & "," & IIf(Trim(Val(txt_penalty)) > 0, txt_penalty, 0) & "," & _
"" & IIf(Trim(Val(txt_gm)) > 0, txt_gm, 0) & "," & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & "," & IIf(Trim(Val(b_hrs)) > 0, b_hrs, 0) & ")"
  Call doSqlInsert(strsql)
  End If
MsgBox "Budget Details  Successfully Updated!", vbInformation, "HO-CSMS"

strsql = "select t_del_mgmt_cost+t_penalty_cost+t_lc_cost+t_fin_cost+t_res_cost+t_spare_cost+t_site_cost+t_non_re_cost+t_shared_cost+t_b2b_cost+t_convey_cost+t_other_exp+t_acco_cost+t_commu_cost+t_admin_cost as tot from tbl_budget where t_amccontractnumber = '" & frmAMC.txtAmcContractNumber.Text & "'"
Call doSqlSelect(strsql, ahdsbudcost)
If ahdsbudcost.RecordCount > 0 Then
frmAMC.txt_bud_mrgn = Round(100 - ((ahdsbudcost!tot / Val(frmAMC.txt_base_cpy)) * 100), 2) & "%"
txt_cur_margin = (frmAMC.txt_base_cpy * (100 - Round((ahdsbudcost!tot / Val(frmAMC.txt_base_cpy)) * 100, 2)) / 100)

'frmAMC.txt_bud_mrgn = Round((ahdsbudcost!tot / Val(frmAMC.txt_base_cpy)) * 100, 2)
End If


End If

txt_res_cnt = ""
 txt_res_cost = ""
 txt_spare_cost = ""
 txt_site_cost = ""
 txt_nonre_oncall = ""
 txt_shared_res_cost = ""
 txt_b2b_cost = ""
 txt_convey = ""
txt_otherexp = ""
 txt_del_mgmnt = ""
lbldelmgmt.Tag = ""
txt_del_mgmnt.Tag = ""
txt_fincost = ""
Unload Me
End Sub

Public Sub doNumControl(ByRef kAscii As Integer, txtNumber As TextBox)
If Not IsNumeric(Chr(kAscii)) And ((kAscii <> 8) And (kAscii <> 46) And (kAscii <> 13)) Then
      kAscii = 0
      Exit Sub
ElseIf kAscii = 46 Then
       If InStr(1, txtNumber, Chr(46)) > 0 Then
          kAscii = 0
          Exit Sub
       End If
ElseIf kAscii = 13 Then
       kAscii = 0
       Exit Sub
End If
End Sub


Private Sub cmdCancel_Click()
txt_res_cnt = ""
 txt_res_cost = ""
 txt_spare_cost = ""
 txt_site_cost = ""
 txt_nonre_oncall = ""
 txt_shared_res_cost = ""
 txt_b2b_cost = ""
 txt_convey = ""
txt_otherexp = ""
 txt_del_mgmnt = ""
Unload Me
End Sub

Private Sub Form_Load()
 Call doFormSettings(Me)

 Dim seldt As New ADODB.Recordset
 If frmAMC.txtbasecontractvalue.Enabled = False Then
 cmdupd.Visible = False
 Else
  cmdupd.Visible = True
 End If
  If DivT <> "22" Then
  b_hrs.Visible = False
  Label31.Visible = False
  Else
   b_hrs.Visible = True
    Label31.Visible = True
  End If

strsql = "select t_del_mgmt + '(' + convert(varchar(10),t_del_mgmt_per) + '%)' as mgt,* from tbl_budget where t_amccontractnumber='" & frmAMC.txtAmcContractNumber.Text & "'"
Call doSqlSelect(strsql, seldt)
If seldt.RecordCount > 0 Then
If seldt("t_res_cnt") <> "" Then txt_res_cnt = seldt("t_res_cnt")
If seldt("t_res_cost") <> "" Then txt_res_cost = seldt("t_res_cost")
If seldt("t_spare_cost") <> "" Then txt_spare_cost = seldt("t_spare_cost")
If seldt("t_site_cost") <> "" Then txt_site_cost = seldt("t_site_cost")
If seldt("t_non_re_cost") <> "" Then txt_nonre_oncall = seldt("t_non_re_cost")
If seldt("t_shared_cost") <> "" Then txt_shared_res_cost = seldt("t_shared_cost")
If seldt("t_b2b_cost") <> "" Then txt_b2b_cost = seldt("t_b2b_cost")
If seldt("n_budget_hrs") <> "" Then b_hrs = seldt("n_budget_hrs")
If seldt("t_convey_cost") <> "" Then txt_convey = seldt("t_convey_cost")
If seldt("t_other_exp") <> "" Then txt_otherexp = seldt("t_other_exp")
If seldt("t_del_mgmt") <> "" Then lbldelmgmt.Tag = seldt("t_del_mgmt")
If seldt("t_del_mgmt_per") <> "" Then txt_del_mgmnt.Tag = seldt("t_del_mgmt_per")

If seldt("mgt") <> "" Then txt_del_mgmnt = seldt("mgt")
If seldt("t_acco_cost") <> "" Then txt_acco = seldt("t_acco_cost")
If seldt("t_commu_cost") <> "" Then txt_commu = seldt("t_commu_cost")
If seldt("t_admin_cost") <> "" Then txt_admin = seldt("t_admin_cost")

If seldt("t_del_mgmt_cost") <> "" Then txt_del_mgmnt_cost = seldt("t_del_mgmt_cost")
If seldt("t_penalty_cost") <> "" Then txt_penalty = seldt("t_penalty_cost")
If seldt("t_lc_cost") <> "" Then txt_lc = seldt("t_lc_cost")

'txt_del_mgmnt_cost = Round(((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp) + Val(txt_acco) + Val(txt_commu) + Val(txt_admin)) * Val(txt_del_mgmnt.Tag)) / 100, 2)
If seldt("t_gm_cost") <> "" Then txt_gm = seldt("t_gm_cost")
If seldt("t_fin_cost") <> "" Then txt_fincost = seldt("t_fin_cost")
If seldt("n_amc_mgn") <> "" Then txt_amc_mgn = seldt("n_amc_mgn")
If seldt("t_amc_jfn") <> "" Then txt_amc_jfn = seldt("t_amc_jfn")
If seldt("n_b2boem_mgn") <> "" Then txt_b2boem_mgn = seldt("n_b2boem_mgn")
If seldt("t_b2boem_jfn") <> "" Then txt_b2boem_jfn = seldt("t_b2boem_jfn")
If seldt("n_b2bafl_mgn") <> "" Then txt_b2bafl_mgn = seldt("n_b2bafl_mgn")
If seldt("t_b2bafl_jfn") <> "" Then txt_b2bafl_jfn = seldt("t_b2bafl_jfn")
If seldt("n_mps_mgn") <> "" Then txt_mps_mgn = seldt("n_mps_mgn")
If seldt("t_mps_jfn") <> "" Then txt_mps_jfn = seldt("t_mps_jfn")
If seldt("n_psoem_mgn") <> "" Then txt_psoem_mgn = seldt("n_psoem_mgn")
If seldt("t_psoem_jfn") <> "" Then txt_psoem_jfn = seldt("t_psoem_jfn")
If seldt("n_psafl_mgn") <> "" Then txt_psafl_mgn = seldt("n_psafl_mgn")
If seldt("t_psafl_jfn") <> "" Then txt_psafl_jfn = seldt("t_psafl_jfn")


End If
 Dim ahdsbudcost As New ADODB.Recordset
strsql = "select t_del_mgmt_cost+t_penalty_cost+t_lc_cost+t_fin_cost+t_res_cost+t_spare_cost+t_site_cost+t_non_re_cost+t_shared_cost+t_b2b_cost+t_convey_cost+t_other_exp+t_acco_cost+t_commu_cost+t_admin_cost as tot from tbl_budget where t_amccontractnumber = '" & frmAMC.txtAmcContractNumber.Text & "'"
Call doSqlSelect(strsql, ahdsbudcost)
If ahdsbudcost.RecordCount > 0 Then
txt_bud_mrgn = Round(100 - ((ahdsbudcost!tot / Val(frmAMC.txt_base_cpy)) * 100), 2) & "%"
'txt_cur_margin = Round(frmAMC.txtbasecontractvalue * (100 - Round((ahdsbudcost!tot / Val(frmAMC.txtbasecontractvalue)) * 100, 2)) / 100, 2)
txt_cur_margin = (frmAMC.txt_base_cpy * (100 - ((ahdsbudcost!tot / Val(frmAMC.txt_base_cpy)) * 100)) / 100)

'txt_bud_mrgn = Round((ahdsbudcost!tot / Val(frmAMC.txt_base_cpy)) * 100, 2)
End If

End Sub

Private Sub imgHelpBudget_Click()
Call doSelbudget(True, txt_del_mgmnt)

End Sub

Private Function doSelbudget(blnFlag As Boolean, txtName As Control)
Dim strsql As String
    'strsql = " Select t_del_mgmt_desc,t_del_mgcode FROM tbl_delmgmnt_master "
    strsql = " Select t_del_mgmt_desc + '(' + convert(varchar(10),t_del_mgmt_cost) + '%)' as mname,t_del_mgmt_cost+t_del_mgcode FROM tbl_delmgmnt_master  "

    Call frmLstVew.dolvwcommonadd(strsql, "Delivery Mgmt List", Replace(Trim(txt_del_mgmnt), "'", "''"), blnFlag)

txt_del_mgmnt.Tag = Left(strSelCode, Len(strSelCode) - 2)
txt_del_mgmnt = strSelName
lbldelmgmt.Tag = Left(strSelName, Len(strSelName) - (Len(txt_del_mgmnt.Tag) + 3))

'txt_del_mgmnt_cost = Round(((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp) + Val(txt_acco) + Val(txt_commu) + Val(txt_admin)) * Val(txt_del_mgmnt.Tag)) / 100, 2)

    'If txtName.Name = "txtOrgLoc" Then lblOrgLoc.Tag = strSelCode
    'If txtName.Name = "txtSupLoc" Then lblSupLoc.Tag = strSelCode

End Function


Private Sub txt_acco_Change()
'txt_del_mgmnt_cost = Round(((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp) + Val(txt_acco) + Val(txt_commu) + Val(txt_admin)) * Val(txt_del_mgmnt.Tag)) / 100, 2)
txt_bud_mrgn = Round(100 - (((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp) + Val(txt_acco) + Val(txt_commu) + Val(txt_admin) + Val(txt_del_mgmnt_cost) + Val(txt_fincost) + Val(txt_penalty) + Val(txt_lc) + Val(txt_acco) + Val(txt_commu) + Val(txt_admin)) / frmAMC.txt_base_cpy) * 100), 2) & "%"

End Sub

Private Sub txt_acco_KeyPress(KeyAscii As Integer)
' Call doNumControl(KeyAscii, txt_acco)
End Sub

Private Sub txt_acco_LostFocus()
If IsNumeric(Val(txt_acco)) = False Then
MsgBox " Accommodation cost should be Numeric"
txt_acco.SetFocus
End If

End Sub

Private Sub txt_admin_Change()
'
'txt_del_mgmnt_cost = Round(((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp)) * Val(txt_del_mgmnt.Tag)) / 100, 2)
txt_bud_mrgn = Round(100 - (((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp) + Val(txt_del_mgmnt_cost) + Val(txt_fincost) + Val(txt_penalty) + Val(txt_lc) + Val(txt_acco) + Val(txt_commu) + Val(txt_admin)) / frmAMC.txt_base_cpy) * 100), 2) & "%"

End Sub

Private Sub txt_admin_KeyPress(KeyAscii As Integer)
' Call doNumControl(KeyAscii, txt_admin)
End Sub

Private Sub txt_admin_LostFocus()
If IsNumeric(Val(txt_admin)) = False Then
MsgBox " Administration  cost should be Numeric"
txt_admin.SetFocus
End If

End Sub

Private Sub txt_b2b_cost_Change()
'txt_del_mgmnt_cost = Round(((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp)) * Val(txt_del_mgmnt.Tag)) / 100, 2)
txt_bud_mrgn = Round(100 - (((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp) + Val(txt_del_mgmnt_cost) + Val(txt_fincost) + Val(txt_penalty) + Val(txt_lc) + Val(txt_acco) + Val(txt_commu) + Val(txt_admin)) / frmAMC.txt_base_cpy) * 100), 2) & "%"
txt_gm = (100 - (((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_b2b_cost)) / frmAMC.txt_base_cpy) * 100)) & ""

End Sub

Private Sub txt_b2b_cost_KeyPress(KeyAscii As Integer)
' Call doNumControl(KeyAscii, txt_b2b_cost)
End Sub

Private Sub txt_b2b_cost_LostFocus()
If IsNumeric(Val(txt_b2b_cost)) = False Then
MsgBox " B2B cost should be Numeric"
txt_b2b_cost.SetFocus
End If

End Sub

Private Sub txt_commu_Change()
'txt_del_mgmnt_cost = Round(((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp) + Val(txt_acco) + Val(txt_commu) + Val(txt_admin)) * Val(txt_del_mgmnt.Tag)) / 100, 2)
txt_bud_mrgn = Round(100 - (((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp) + Val(txt_acco) + Val(txt_commu) + Val(txt_admin) + Val(txt_del_mgmnt_cost) + Val(txt_fincost) + Val(txt_penalty) + Val(txt_lc) + Val(txt_acco) + Val(txt_commu) + Val(txt_admin)) / frmAMC.txt_base_cpy) * 100), 2) & "%"

End Sub

Private Sub txt_commu_KeyPress(KeyAscii As Integer)

 'Call doNumControl(KeyAscii, txt_commu)
End Sub

Private Sub txt_commu_LostFocus()
If IsNumeric(Val(txt_commu)) = False Then
MsgBox " Communication cost should be Numeric"
txt_commu.SetFocus
End If

End Sub

Private Sub txt_convey_Change()
'txt_del_mgmnt_cost = Round(((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp)) * Val(txt_del_mgmnt.Tag)) / 100, 2)
txt_bud_mrgn = Round(100 - (((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp) + Val(txt_del_mgmnt_cost) + Val(txt_fincost) + Val(txt_penalty) + Val(txt_lc) + Val(txt_penalty) + Val(txt_lc) + Val(txt_acco) + Val(txt_commu) + Val(txt_admin)) / frmAMC.txt_base_cpy) * 100), 2) & "%"

End Sub

Private Sub txt_convey_KeyPress(KeyAscii As Integer)
' Call doNumControl(KeyAscii, txt_convey)
End Sub

Private Sub txt_convey_LostFocus()
If IsNumeric(Val(txt_convey)) = False Then
MsgBox "Conveyance cost should be Numeric"
txt_convey.SetFocus
End If

End Sub

Private Sub txt_del_mgmnt_cost_Change()
'If IsNumeric(txt_del_mgmnt_cost) = False Then
'MsgBox " Delivery Mgmt. Cost  should be Numeric"
'txt_del_mgmnt_cost.SetFocus
'End If
txt_bud_mrgn = Round(100 - (((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp) + Val(txt_del_mgmnt_cost) + Val(txt_fincost) + Val(txt_penalty) + Val(txt_lc) + Val(txt_acco) + Val(txt_commu) + Val(txt_admin)) / frmAMC.txt_base_cpy) * 100), 2) & "%"

End Sub

Private Sub txt_del_mgmnt_cost_LostFocus()
If IsNumeric(Val(txt_del_mgmnt_cost)) = False Then
MsgBox " Delivery Mgmt. Cost  should be Numeric"
txt_del_mgmnt_cost.SetFocus
End If
End Sub

Private Sub txt_fincost_Change()
txt_bud_mrgn = Round(100 - (((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp) + Val(txt_del_mgmnt_cost) + Val(txt_fincost) + Val(txt_penalty) + Val(txt_lc) + Val(txt_acco) + Val(txt_commu) + Val(txt_admin)) / frmAMC.txt_base_cpy) * 100), 2) & "%"
End Sub

Private Sub txt_fincost_KeyPress(KeyAscii As Integer)
' Call doNumControl(KeyAscii, txt_fincost)
End Sub

Private Sub txt_fincost_LostFocus()
If IsNumeric(Val(txt_fincost)) = False Then
MsgBox " Finance cost should be Numeric"
txt_fincost.SetFocus
End If

End Sub

Private Sub txt_gm_Change()
'txt_bud_mrgn = (100 - Round(((Val(txt_gm) + Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp) + Val(txt_del_mgmnt_cost) + Val(txt_fincost) + Val(txt_penalty) + Val(txt_lc) + Val(txt_penalty) + Val(txt_lc) + Val(txt_acco) + Val(txt_commu) + Val(txt_admin)) / frmAMC.txt_base_cpy) * 100, 2)) & "%"
End Sub

Private Sub txt_lc_Change()
txt_bud_mrgn = (100 - Round(((Val(txt_gm) + Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp) + Val(txt_del_mgmnt_cost) + Val(txt_fincost) + Val(txt_penalty) + Val(txt_lc) + Val(txt_acco) + Val(txt_commu) + Val(txt_admin)) / frmAMC.txt_base_cpy) * 100, 2)) & "%"

End Sub

Private Sub txt_lc_LostFocus()
If IsNumeric(Val(txt_lc)) = False Then
MsgBox " LC should be Numeric"
txt_lc.SetFocus
End If
End Sub

Private Sub txt_nonre_oncall_Change()
'txt_del_mgmnt_cost = Round(((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp)) * Val(txt_del_mgmnt.Tag)) / 100, 2)
txt_bud_mrgn = Round(100 - (((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp) + Val(txt_del_mgmnt_cost) + Val(txt_fincost) + Val(txt_penalty) + Val(txt_lc) + Val(txt_penalty) + Val(txt_lc) + Val(txt_acco) + Val(txt_commu) + Val(txt_admin)) / frmAMC.txt_base_cpy) * 100), 2) & "%"
txt_gm = (100 - (((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_b2b_cost)) / frmAMC.txt_base_cpy) * 100)) & ""

End Sub

Private Sub txt_nonre_oncall_KeyPress(KeyAscii As Integer)
' Call doNumControl(KeyAscii, txt_nonre_oncall)
End Sub

Private Sub txt_nonre_oncall_LostFocus()
If IsNumeric(Val(txt_nonre_oncall)) = False Then
MsgBox " Non Re Site Exp. should be Numeric"
txt_nonre_oncall.SetFocus
End If

End Sub

Private Sub txt_otherexp_Change()
'txt_del_mgmnt_cost = Round(((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp)) * Val(txt_del_mgmnt.Tag)) / 100, 2)
txt_bud_mrgn = Round(100 - (((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp) + Val(txt_del_mgmnt_cost) + Val(txt_fincost) + Val(txt_penalty) + Val(txt_lc) + Val(txt_acco) + Val(txt_commu) + Val(txt_admin)) / frmAMC.txt_base_cpy) * 100), 2) & "%"

End Sub

Private Sub txt_otherexp_KeyPress(KeyAscii As Integer)
' Call doNumControl(KeyAscii, txt_otherexp)
End Sub

Private Sub txt_otherexp_LostFocus()
If IsNumeric(Val(txt_otherexp)) = False Then
MsgBox " Other Expenses should be Numeric"
txt_otherexp.SetFocus
End If

End Sub

Private Sub txt_penalty_Change()
txt_bud_mrgn = (100 - Round(((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp) + Val(txt_del_mgmnt_cost) + Val(txt_fincost) + Val(txt_penalty) + Val(txt_lc) + Val(txt_acco) + Val(txt_commu) + Val(txt_admin)) / frmAMC.txt_base_cpy) * 100, 2)) & "%"

End Sub

Private Sub txt_penalty_LostFocus()
If IsNumeric(Val(txt_penalty)) = False Then
MsgBox " Penalty  should be Numeric"
txt_penalty.SetFocus
End If
End Sub

Private Sub txt_res_cnt_KeyPress(KeyAscii As Integer)
' Call doNumControl(KeyAscii, txt_res_cnt)
End Sub

Private Sub txt_res_cnt_LostFocus()
If IsNumeric(Val(txt_res_cnt)) = False Then
MsgBox " Resource Count should be Numeric"
txt_res_cnt.SetFocus
Exit Sub
End If
End Sub

Private Sub txt_res_cost_Change()
'txt_del_mgmnt_cost = Round(((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp)) * Val(txt_del_mgmnt.Tag)) / 100, 2)
txt_bud_mrgn = Round(100 - (((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp) + Val(txt_del_mgmnt_cost) + Val(txt_fincost) + Val(txt_penalty) + Val(txt_lc) + Val(txt_acco) + Val(txt_commu) + Val(txt_admin)) / frmAMC.txt_base_cpy) * 100), 2) & "%"
txt_gm = (100 - (((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_b2b_cost)) / frmAMC.txt_base_cpy) * 100)) & ""

End Sub

Private Sub txt_res_cost_KeyPress(KeyAscii As Integer)
' Call doNumControl(KeyAscii, txt_res_cost)
End Sub

Private Sub txt_res_cost_LostFocus()
If IsNumeric(Val(txt_res_cost)) = False Then
MsgBox " Resource cost should be Numeric"
txt_res_cost.SetFocus
Exit Sub
End If
End Sub

Private Sub txt_shared_res_cost_Change()
'txt_del_mgmnt_cost = Round(((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp)) * Val(txt_del_mgmnt.Tag)) / 100, 2)
txt_bud_mrgn = Round(100 - (((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp) + Val(txt_del_mgmnt_cost) + Val(txt_fincost) + Val(txt_penalty) + Val(txt_lc) + Val(txt_acco) + Val(txt_commu) + Val(txt_admin)) / frmAMC.txt_base_cpy) * 100), 2) & "%"

End Sub

Private Sub txt_shared_res_cost_KeyPress(KeyAscii As Integer)
' Call doNumControl(KeyAscii, txt_shared_res_cost)
End Sub

Private Sub txt_shared_res_cost_LostFocus()
If IsNumeric(Val(txt_shared_res_cost)) = False Then
MsgBox " Shared Resource cost should be Numeric"
txt_shared_res_cost.SetFocus
End If
End Sub

Private Sub txt_site_cost_Change()
'txt_del_mgmnt_cost = Round(((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp)) * Val(txt_del_mgmnt.Tag)) / 100, 2)
txt_bud_mrgn = Round(100 - (((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp) + Val(txt_del_mgmnt_cost) + Val(txt_fincost) + Val(txt_penalty) + Val(txt_lc) + Val(txt_acco) + Val(txt_commu) + Val(txt_admin)) / frmAMC.txt_base_cpy) * 100), 2) & "%"
txt_gm = (100 - (((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_b2b_cost)) / frmAMC.txt_base_cpy) * 100)) & ""

End Sub

Private Sub txt_site_cost_KeyPress(KeyAscii As Integer)
' Call doNumControl(KeyAscii, txt_spare_cost)
End Sub

Private Sub txt_site_cost_LostFocus()
If IsNumeric(Val(txt_site_cost)) = False Then
MsgBox " Site cost should be Numeric"
txt_site_cost.SetFocus
End If

End Sub

Private Sub txt_spare_cost_Change()
'txt_del_mgmnt_cost = Round(((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp)) * Val(txt_del_mgmnt.Tag)) / 100, 2)
txt_bud_mrgn = Round(100 - (((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_shared_res_cost) + Val(txt_b2b_cost) + Val(txt_convey) + Val(txt_otherexp) + Val(txt_del_mgmnt_cost) + Val(txt_fincost) + Val(txt_penalty) + Val(txt_lc) + Val(txt_acco) + Val(txt_commu) + Val(txt_admin)) / frmAMC.txt_base_cpy) * 100), 2) & "%"
txt_gm = (100 - (((Val(txt_res_cost) + Val(txt_spare_cost) + Val(txt_site_cost) + Val(txt_nonre_oncall) + Val(txt_b2b_cost)) / frmAMC.txt_base_cpy) * 100)) & ""

End Sub

Private Sub txt_spare_cost_KeyPress(KeyAscii As Integer)
' Call doNumControl(KeyAscii, txt_spare_cost)
End Sub

Private Sub txt_spare_cost_LostFocus()
If IsNumeric(Val(txt_spare_cost)) = False Then
MsgBox " Spare cost should be Numeric"
txt_spare_cost.SetFocus
End If
End Sub
