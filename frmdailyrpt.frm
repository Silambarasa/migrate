VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmdailyrpt 
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   2670
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   5640
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   2670
   ScaleWidth      =   5640
   ShowInTaskbar   =   0   'False
   WindowState     =   2  'Maximized
   Begin VB.CommandButton cmdok 
      Caption         =   "Ok"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1560
      TabIndex        =   3
      Top             =   1080
      Width           =   855
   End
   Begin VB.CommandButton cmdclose 
      Caption         =   "Cancel"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2520
      TabIndex        =   2
      Top             =   1080
      Width           =   855
   End
   Begin MSComCtl2.DTPicker DTPfrom 
      Height          =   315
      Left            =   1920
      TabIndex        =   0
      Top             =   600
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CalendarBackColor=   14737632
      CalendarForeColor=   12582912
      CalendarTitleForeColor=   12582912
      CalendarTrailingForeColor=   12582912
      CustomFormat    =   "dd/MM/yyyy"
      Format          =   55705603
      CurrentDate     =   37310
   End
   Begin VB.Label lblFormHeading 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Daily Performance Measurement"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   285
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   5595
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Date"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00400040&
      Height          =   195
      Left            =   1440
      TabIndex        =   1
      Top             =   660
      Width           =   405
   End
End
Attribute VB_Name = "frmdailyrpt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Dim Report As New crstdailyrpt


Private Sub Command3_Click()
report.Export True
End Sub

Private Sub cmdclose_Click()
Unload Me

End Sub

Private Sub cmdok_Click()
Dim adrscallop As New adodb.Recordset
Dim adrscallreg As New adodb.Recordset
Dim adrscallat As New adodb.Recordset
Dim adrscallcomp As New adodb.Recordset
Dim adrscallpend As New adodb.Recordset
Dim adrsengno As New adodb.Recordset
Dim adrsatt2 As New adodb.Recordset
Dim adrsatt4 As New adodb.Recordset
Dim adrsatt8 As New adodb.Recordset
Dim adrsatt8gt As New adodb.Recordset
Dim adrscomp4 As New adodb.Recordset
Dim adrscomp8 As New adodb.Recordset
Dim adrscomp24 As New adodb.Recordset
Dim adrscomp24gt As New adodb.Recordset
Dim adrspendsp As New adodb.Recordset
Dim adrspendas As New adodb.Recordset
Dim adrspendoth As New adodb.Recordset
Dim adrsarea As New adodb.Recordset
Dim adrstotengno As New adodb.Recordset
Dim adrstotengfld As New adodb.Recordset
Dim adrstotengres As New adodb.Recordset
Dim adrscomprepspare As New adodb.Recordset
Dim adrscomprepwspare As New adodb.Recordset
Dim adrsunassign As New adodb.Recordset
Dim adrsassnotatt As New adodb.Recordset
'Dim adrsarea1 As New adodb.Recordset
Dim report As New rptdailyrpt
Dim frmviewer As New frmReport
ddate = Format(DTPfrom, glblDateFormat)
Call doSqlSelect("SELECT count(*) AS engop From tbl_callheader WHERE  d_regdate <= datevalue(dateadd('d',-1,'" & ddate & "')) and t_callstatus='Pending'", adrscallop)
Call doSqlSelect("SELECT count(*) AS engalt From tbl_callheader WHERE  d_regdate = datevalue('" & ddate & "') and B_EngAlloted=yes", adrscallreg)
Call doSqlSelect("select count(*) as no from tbl_calldetails as a,tbl_callheader as b where a.D_AttendedDate = datevalue('" & ddate & "') and b.n_recordid=a.headerrec_id", adrscallat)
Call doSqlSelect("SELECT count(*) AS engcmp From tbl_callheader WHERE d_completeddate = datevalue('" & ddate & "') and t_callstatus='completed'", adrscallcomp)
Call doSqlSelect("SELECT count(*) AS engpend From tbl_callheader WHERE d_regdate<=datevalue('" & ddate & "') and t_callstatus='Pending'", adrscallpend)
Call doSqlSelect("select distinct count(t_engineercode) from tbl_callheader", adrsengno)
Call doSqlSelect("select count(a.t_regno) as attn2 from tbl_callheader as a,tbl_calldetails as b where a.n_recordid = b.HeaderRec_Id and a.d_regdate = datevalue('" & ddate & "') and a.t_callstatus='Pending' and b.D_AttendedDate = datevalue('" & ddate & "') and t_cancelflag='A' and N_Visits >0 and  n_reg_vs_first_atnd <= 2", adrsatt2) 'N_Visits >0 and  n_reg_vs_first_atnd <= 2",)
Call doSqlSelect("select count(a.t_regno) as attn4 from tbl_callheader as a,tbl_calldetails as b where a.n_recordid = b.HeaderRec_Id and a.d_regdate = datevalue('" & ddate & "') and a.t_callstatus='Pending' and b.D_AttendedDate = datevalue('" & ddate & "') and t_cancelflag='A' and N_Visits >0 and  n_reg_vs_first_atnd>2 and n_reg_vs_first_atnd <= 4", adrsatt4)
Call doSqlSelect("select count(a.t_regno) as attn8 from tbl_callheader as a,tbl_calldetails as b where a.n_recordid = b.HeaderRec_Id and a.d_regdate = datevalue('" & ddate & "') and a.t_callstatus='Pending' and b.D_AttendedDate = datevalue('" & ddate & "') and t_cancelflag='A' and N_Visits>0 and  n_reg_vs_first_atnd>4 and n_reg_vs_first_atnd <= 8", adrsatt8)
Call doSqlSelect("select count(a.t_regno) as attnn8gt from tbl_callheader as a,tbl_calldetails as b where a.n_recordid = b.HeaderRec_Id and a.d_regdate = datevalue('" & ddate & "') and a.t_callstatus='pending' and b.D_AttendedDate = datevalue('" & ddate & "') and t_cancelflag='A' and N_Visits>0 and n_reg_vs_first_atnd > 8", adrsatt8gt)
Call doSqlSelect("select count(*) as comp2 from tbl_callheader where t_callstatus='Completed' and D_CompletedDate = datevalue('" & ddate & "') and d_regdate = D_CompletedDate and T_cancelflag ='A' and N_Visits >0 and T_CallStatus ='Completed' and  N_reg_vs_comp>0 and N_reg_vs_comp < 4", adrscomp4)
Call doSqlSelect("select count(*) as comp8 from tbl_callheader where t_callstatus='Completed' and D_CompletedDate = datevalue('" & ddate & "') and d_regdate = D_CompletedDate and N_reg_vs_comp>4 and N_reg_vs_comp <= 8", adrscomp8)
Call doSqlSelect("select count(*) as comp24 from tbl_callheader where t_callstatus='Completed' and D_CompletedDate = datevalue('" & ddate & "') and d_regdate < D_CompletedDate and N_reg_vs_comp>8 and N_reg_vs_comp <=  24", adrscomp24)
Call doSqlSelect("select count(*) as comp24gt from tbl_callheader where t_callstatus='Completed' and D_CompletedDate = datevalue('" & ddate & "') and d_regdate < D_CompletedDate", adrscomp24gt)
Call doSqlSelect("select count(a.t_regno) as sp from tbl_callheader as a,tbl_calldetails as b where a.n_recordid = b.HeaderRec_Id and a.d_regdate <= datevalue('" & ddate & "') and a.t_callstatus='Pending' and b.T_PendingReason='Pending For Spares'", adrspendsp)
Call doSqlSelect("select count(a.t_regno) as asis from tbl_callheader as a,tbl_calldetails as b where a.n_recordid = b.HeaderRec_Id and a.d_regdate <= datevalue('" & ddate & "') and a.t_callstatus='Pending' and b.T_PendingReason='Pending For Assistence'", adrspendas)
Call doSqlSelect("select count(a.t_regno) as oth from tbl_callheader as a,tbl_calldetails as b where a.n_recordid = b.HeaderRec_Id and a.d_regdate <= datevalue('" & ddate & "') and a.t_callstatus='Pending' and b.T_PendingReason='Pending For Others'", adrspendoth)
Call doSqlSelect("select distinct count(a.t_engineercode) from tbl_engineer a,tbl_source b where a.t_sourceid=b.t_sourceid and a.t_isonjob='A'", adrstotengno)
Call doSqlSelect("select distinct count(a.t_engineercode) from tbl_engineer a,tbl_source b where a.t_sourceid=b.t_sourceid and a.t_eng_type='FLD' and a.t_isonjob='A'", adrstotengfld)
Call doSqlSelect("select distinct count(a.t_engineercode) from tbl_engineer a,tbl_source b where a.t_sourceid=b.t_sourceid and a.t_eng_type='RES' and a.t_isonjob='A'", adrstotengres)
Call doSqlSelect("select count(B_HWReplace) from tbl_callheader where b_hwreplace=true and D_CompletedDate=datevalue('" & Trim(ddate) & "')", adrscomprepspare)
Call doSqlSelect("select count(B_HWReplace) from tbl_callheader where b_hwreplace=false and D_CompletedDate=datevalue('" & Trim(ddate) & "')", adrscomprepwspare)
Call doSqlSelect("select count(b_engalloted) from tbl_callheader where d_regdate=datevalue('" & Trim(ddate) & "') and b_engalloted=false", adrsunassign)
Call doSqlSelect("select count(*) from tbl_callheader where b_engalloted=true and d_regdate=datevalue('" & Trim(ddate) & "') and t_regno not in (select a.t_regno from tbl_callheader a,tbl_calldetails b where a.n_recordid=b.headerrec_id)", adrsassnotatt)
report.datetxt.SetText Format(ddate, glblDateFormat)
report.op.SetText Trim(adrscallop(0))
report.att.SetText Trim(adrscallat(0))
report.reg.SetText Trim(adrscallreg(0))
report.comp.SetText Trim(adrscallcomp(0))
report.pend.SetText Trim(adrscallpend(0))
report.r2.SetText Trim(adrsatt2(0))
report.r4.SetText Trim(adrsatt4(0))
report.r8.SetText Trim(adrsatt8(0))
report.rgt8.SetText Trim(adrsatt8gt(0))
report.c4.SetText Trim(adrscomp4(0))
report.c8.SetText Trim(adrscomp8(0))
report.c24.SetText Trim(adrscomp24(0))
report.cgt24.SetText Trim(adrscomp24gt(0))
report.psp.SetText Trim(adrspendsp(0))
report.pas.SetText Trim(adrspendas(0))
report.poth.SetText Trim(adrspendoth(0))
Call doSqlSelect("select a.t_aname from tbl_area a,tbl_source b where a.t_sourceid=b.t_sourceid", adrsarea)
report.locarea.SetText Trim(adrsarea(0))
report.totempno.SetText Trim(adrstotengno(0))
report.totfldempno.SetText Trim(adrstotengfld(0))
report.totresno.SetText Trim(adrstotengres(0))
report.comprepspare.SetText Trim(adrscomprepspare(0))
report.comprepwspare.SetText Trim(adrscomprepwspare(0))
report.unasscalls.SetText Trim(adrsunassign(0))
report.notattcalls.SetText Trim(adrsassnotatt(0))
'Report.Export
    frmviewer.CRCommonViewer.ReportSource = report
    Screen.MousePointer = vbHourglass
    frmviewer.CRCommonViewer.ViewReport
    Call dofrmPosition(frmviewer)
    Screen.MousePointer = vbDefault
End Sub

Private Sub Form_Load()
DTPfrom.Value = Date
Call doFormSettings(Me)
End Sub




