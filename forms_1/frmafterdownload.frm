VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmafterdownload 
   BorderStyle     =   0  'None
   ClientHeight    =   3030
   ClientLeft      =   1995
   ClientTop       =   7005
   ClientWidth     =   7185
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   OLEDropMode     =   1  'Manual
   ScaleHeight     =   5.345
   ScaleLeft       =   50
   ScaleMode       =   0  'User
   ScaleWidth      =   12.673
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      Height          =   1335
      Left            =   480
      TabIndex        =   2
      Top             =   480
      Width           =   6375
      Begin VB.CommandButton cmdCancel 
         Caption         =   "Close"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   3600
         TabIndex        =   6
         Top             =   480
         Width           =   1595
      End
      Begin VB.CommandButton cmdProcess 
         Caption         =   "Process"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   1320
         TabIndex        =   3
         Top             =   480
         Width           =   1595
      End
      Begin VB.Shape Shape1 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   1185
         Left            =   30
         Top             =   120
         Width           =   6320
      End
   End
   Begin MSComctlLib.ProgressBar ProgressBar 
      Height          =   375
      Left            =   480
      TabIndex        =   0
      Top             =   2160
      Width           =   6375
      _ExtentX        =   11245
      _ExtentY        =   661
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.Label lblFormHeading 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "DATA TRANSFER AFTER DOWNLOAD"
      ForeColor       =   &H00000080&
      Height          =   285
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   6915
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Status :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   195
      Left            =   5880
      TabIndex        =   4
      Top             =   0
      Width           =   675
   End
   Begin VB.Shape shsignal 
      FillColor       =   &H000000FF&
      FillStyle       =   0  'Solid
      Height          =   255
      Left            =   6360
      Shape           =   2  'Oval
      Top             =   0
      Width           =   495
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Processing is Going On, Please wait ..."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   360
      Left            =   480
      TabIndex        =   1
      Top             =   1800
      Width           =   4845
   End
End
Attribute VB_Name = "frmafterdownload"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'Dim db As New ADODB.Connection
'Dim db1 As New ADODB.Connection
Dim adcndown As New ADODB.Connection
Dim rs As New ADODB.Recordset
Dim rs1 As New ADODB.Recordset

Sub masterrecords()
Dim adrsmasterpath As New ADODB.Recordset
Dim adrssource As New ADODB.Recordset
Dim adrstransdet As New ADODB.Recordset
Dim adrseng As New ADODB.Recordset
Dim adrsprob As New ADODB.Recordset
Dim adrscancel As New ADODB.Recordset
Dim adrstransupdate As New ADODB.Recordset
Dim adrscustmax As New ADODB.Recordset
Dim adrsvendormax As New ADODB.Recordset
Dim adrscsttypemax As New ADODB.Recordset
Dim adrstypemax As New ADODB.Recordset
Dim adrsmodelmax As New ADODB.Recordset
Dim adrsstatemax As New ADODB.Recordset
Dim adrsengmax As New ADODB.Recordset
Dim adrsprobmax As New ADODB.Recordset
Dim adrscancelmax As New ADODB.Recordset
Dim adrsinstmap As New ADODB.Recordset
Dim adrschkinstmap As New ADODB.Recordset
Dim adrschksun As New ADODB.Recordset
Dim dttrandate As Date
Dim strsource As String
Dim strRegion As String
Dim insthdr As Date
Dim CallRegistration1 As Date
Dim instfihdr As Date
Dim amcheader As Date
Dim custdates As Date
Dim Pra_header1 As Date
Dim instmin As Date
Dim pra_billing_header1 As Date
Dim cstdtls As Date
Dim prosdate As Date
Dim custloc As Date
Dim cstmax As Date
Dim vendormax As Date
Dim typemax As Date
Dim modelmax As Date
Dim statemax As Date
Dim EngMax As Date
Dim AreaMax As Date
Dim csttypemax As Date
Dim probmax As Date
Dim cancelmax As Date
Dim srcid As String
Dim strsql As String
Dim skilllvl1 As Date
Dim CERT1 As Date
Dim ENGCERT1 As Date
Dim ENGSKILL1 As Date
'Dim CALHOL As Date
Dim EngcertMax As Date
Dim EngskillMax As Date
Dim skillMax As Date
Dim certtMax As Date
Dim pmfreqtMax As Date
Dim sertypetMax As Date
Dim CUSTNAME1 As Date
Dim CUSTDEPT1 As Date
Dim adrsareamax As New ADODB.Recordset
Dim adrsareasel As New ADODB.Recordset
Dim adrsstatesel As New ADODB.Recordset
Dim adrshosel As New ADODB.Recordset
Dim adrsdisparea As New ADODB.Recordset
'Dim adrsinstmap As New ADODB.Recordset
'Dim sourceid As String
'Set db = New ADODB.Connection
Set adcndown = New ADODB.Connection
'Set rs = New ADODB.Recordset
'Set rs1 = New ADODB.Recordset
ProgressBar.Value = ProgressBar.Value + 2
'db.Open "dsn=amctype", "", ""
adcndown.Open "dsn=download", "", ""
'Call doSqlSelect("select T_Csms_Master_Path as sourceid from Tbl_source", adrsmasterpath)
'If adrsmasterpath.RecordCount > 0 Then
'    sourceid = adrsmasterpath!sourceid
'End If


'Call doSqlSelect("select T_sourceid as source from Tbl_source", adrssource)
'If adrssource.RecordCount > 0 Then
'    source = rs!source
'End If
'adcndown.Execute ("INSERT INTO Tbl_Engineer_temp IN '" + udtsourceInfo.strMasterPath + "' SELECT * FROM Tbl_Engineer")
On Error Resume Next
'Call doSqlInsert("INSERT INTO Tbl_Engineer_temp SELECT * FROM Tbl_Engineer IN '" + udtsourceInfo.strMasterPath + "'")
'Call doSqlInsert("insert into tbl_engineer(N_Recordid,T_EngineerCode,T_EngineerName,T_Type,T_Pwd,T_isonjob,T_sourceid,D_updateddate) select N_Recordid,T_EngineerCode,T_EngineerName,T_Type,T_Pwd,T_isonjob,T_sourceid,D_updateddate from tbl_Engineer_temp where tbl_Engineer_temp.n_recordid not in(select Tbl_engineer.n_recordid from tbl_Engineer)")
'Set rs = db.Execute("select count(*) from tbl_engineer_temp where n_recordid in(select n_recordid from tbl_engineer)")
'If Val(rs.Fields(0)) > 0 Then
    'Call doSqlSelect("select * from tbl_engineer_temp where n_recordid in (select n_recordid from tbl_engineer)", adrseng)
   ' If adrseng.RecordCount > 0 Then
'       adrseng.MoveFirst
'       While Not adrseng.EOF
'            Call doSqlUpdate("update tbl_engineer set T_EngineerCode='" & Trim(adrseng!t_engineercode) & "',t_engineername='" & Trim(adrseng!t_engineername) & "',T_Type='" & Trim(adrseng!T_Type) & "',T_Eng_Type='" & Trim(adrseng!T_Eng_Type) & "',T_Pwd='" & Trim(adrseng!T_Pwd) & "',T_isonjob='" & Trim(adrseng!T_isonjob) & "',T_ResName='" & Trim(adrseng!T_ResName) & "',T_MailID='" & Trim(adrseng!T_MailID) & "',T_sourceid='" & Trim(adrseng!t_sourceid) & "',D_updateddate=" & glblDateConnect & adrseng!D_updateddate & glblDateConnect & " where n_recordid=" & Trim(adrseng!n_recordid) & " ")
'            adrseng.MoveNext
'       Wend
'    End If
'Call doSqlUpdate("update tbl_engineer set b_exemployee=1 where t_sourceid='" & Trim(udtsourceInfo.strSourceID) & "' ")
'Set rs = db.Execute("select count(*) from tbl_engineer")
'If Val(rs.Fields(0)) > 0 Then
'    Call doSqlSelect("select  n_recordid,t_engineername,t_engineercode from tbl_engineer", adrseng)
'    If adrseng.RecordCount > 0 Then
'        adrseng.MoveFirst
'        While Not adrseng.EOF
'            Call doSqlUpdate("update tbl_engineer set t_namecode='" & Trim(adrseng!t_engineername) & " " & Trim(adrseng!t_engineercode) & "' where n_recordid=" & Trim(adrseng!n_recordid) & " ")
'            adrseng.MoveNext
'        Wend
'    End If
Call doSqlDelete("delete from Tbl_Engineer where t_engineercode in(select t_engineercode from down...tbl_engineer)")
'Call doSqlInsert("INSERT INTO Tbl_engineer(D_updateddate,N_Recordid,T_EngineerCode,T_EngineerName,T_Type,t_eng_type,t_resname,t_mailid,T_Pwd,T_isonjob,t_grade,t_education,n_experience,t_mobile,t_pager,t_resiphone,t_sourceid,t_tempaddr,t_premaddr,t_employeecode) SELECT replace(convert(varchar(10),d_updateddate,102),'.','-'),n_Recordid,T_EngineerCode,T_EngineerName,T_Type,t_eng_type,t_resname,t_mailid,T_Pwd,T_isonjob,t_grade,t_education,n_experience,t_mobile,t_pager,t_resiphone,t_sourceid,t_tempaddr,t_premaddr,t_employeecode FROM down...Tbl_engineer")
Call doSqlInsert("INSERT INTO Tbl_engineer(D_updateddate,N_Recordid,T_EngineerCode,T_EngineerName,T_Type,t_eng_type,t_resname,t_mailid,T_Pwd,T_isonjob,t_grade,t_education,n_experience,t_mobile,t_pager,t_resiphone,t_sourceid,t_tempaddr,t_premaddr,t_employeecode) SELECT replace(convert(varchar(10),d_updateddate,102),'.','-'),n_Recordid,T_EngineerCode,T_EngineerName,T_Type,t_eng_type,t_resname,t_mailid,T_Pwd,T_isonjob,t_grade,t_education,n_experience,t_mobile,t_pager,t_resiphone,t_sourceid,t_tempaddr,t_premaddr,t_employeecode FROM Tbl_engineer")

ProgressBar.Value = ProgressBar.Value + 2
'*********************NEWPGM BEGINS**********************
'Call doSqlDelete("delete from Tbl_Engineer_temp")
'
''adcndown.Execute ("INSERT INTO Tbl_Area_temp IN '" + udtsourceInfo.strMasterPath + "' SELECT * FROM Tbl_Area ")
'Call doSqlInsert("INSERT INTO Tbl_Area_temp(D_updateddate,T_AName,N_recordid,T_AShortName,t_region_name) SELECT replace(convert(varchar(10),d_updateddate,102),'.','-'),T_AName,N_recordid,T_AShortName,t_region_name FROM down...Tbl_Area")
'Call doSqlInsert("insert into tbl_Area select * from tbl_area_temp where tbl_Area_temp.n_recordid not in (select Tbl_area.n_recordid from tbl_Area)")
'Call doSqlUpdate("update tbl_area set tbl_area.t_aname=b.t_aname,tbl_area.T_Region_Name=b.T_Region_Name,tbl_area.D_updateddate=b.D_updateddate from tbl_area ,tbl_area_temp b where tbl_area.n_recordid=b.n_recordid and b.n_recordid in (select b.n_recordid from tbl_area as b)")
'
'
'ProgressBar.Value = ProgressBar.Value + 2
'Call doSqlDelete("delete from Tbl_Area_temp")
'
'ProgressBar.Value = ProgressBar.Value + 2
''adcndown.Execute ("INSERT INTO Tbl_vendor_temp IN '" + udtsourceInfo.strMasterPath + "' SELECT * FROM Tbl_vendor ")
'Call doSqlInsert("INSERT INTO tbl_vendor_temp(d_updateddate,t_vendorname,n_recordid) SELECT replace(convert(varchar(10),d_updateddate,102),'.','-'),t_vendorname,n_recordid FROM down...Tbl_vendor")
'Call doSqlInsert("insert into Tbl_vendor select * from tbl_vendor_temp where tbl_vendor_temp.n_recordid not in (select Tbl_vendor.n_recordid from tbl_vendor)")
'ProgressBar.Value = ProgressBar.Value + 2
'Call doSqlDelete("delete from Tbl_vendor_temp")
'
''adcndown.Execute ("INSERT INTO Tbl_state_temp IN '" + udtsourceInfo.strMasterPath + "' SELECT * FROM Tbl_state ")
'Call doSqlInsert("INSERT INTO Tbl_state_temp(D_updateddate,T_StateName,N_recordid) SELECT replace(convert(varchar(10),d_updateddate,102),'.','-'),T_StateName,N_recordid FROM down...Tbl_state")
'
'ProgressBar.Value = ProgressBar.Value + 2
'Call doSqlInsert("insert into Tbl_state select * from tbl_state_temp where tbl_state_temp.n_recordid not in(select Tbl_state.n_recordid from tbl_state)")
'Call doSqlSelect("select * from tbl_state_temp where n_recordid in (select n_recordid from tbl_state)", adrsstatesel)
'Call doSqlUpdate("update tbl_state set tbl_state.T_StateName=b.T_StateName,tbl_state.D_updateddate=b.D_updateddate from tbl_state ,tbl_state_temp b where tbl_state.n_recordid=b.n_recordid and b.n_recordid in (select b.n_recordid from tbl_state b)")
'
'
'Call doSqlDelete("delete from Tbl_state_temp")
'
'ProgressBar.Value = ProgressBar.Value + 2
''adcndown.Execute ("INSERT INTO ho_customer_temp in '" + udtsourceInfo.strMasterPath + "' SELECT * FROM ho_customer ")
'Call doSqlInsert("INSERT INTO ho_customer_temp(D_Date,HO_CustCode,HO_Custname,Sector,Segment,N_recordID) SELECT replace(convert(varchar(10),D_Date,102),'.','-'),HO_CustCode,HO_Custname,Sector,Segment,N_recordID FROM down...ho_customer")
'Call doSqlInsert("insert into ho_customer select * from ho_customer_temp where ho_customer_temp.n_recordid not in(select ho_customer.n_recordid from ho_customer)")
'Call doSqlUpdate("update ho_customer set ho_customer.ho_custname=b.ho_custname,ho_customer.sector=b.sector,ho_customer.segment=b.segment,ho_customer.d_date=b.d_date from ho_customer,ho_customer_temp b where ho_customer.n_recordid=b.n_recordid and b.n_recordid in (select b.n_recordid from ho_customer b)")
'
'Call doSqlDelete("delete from ho_customer_temp")
'ProgressBar.Value = ProgressBar.Value + 2
'Me.Refresh
'Call doSqlInsert("INSERT INTO tbl_region_temp(D_updateddate,T_RName,N_recordid,T_LShortName) SELECT replace(convert(varchar(10),d_updateddate,102),'.','-'),T_RName,N_recordid,T_LShortName FROM down...tbl_region")
'Call doSqlInsert("insert into tbl_region select * from tbl_region_temp where tbl_region_temp.n_recordid not in (select tbl_region.n_recordid from tbl_region)")
'Call doSqlUpdate("update tbl_region set tbl_region.T_RName=b.T_RName from tbl_region,tbl_region_temp b where tbl_region.n_recordid=b.n_recordid and b.n_recordid in (select b.n_recordid from tbl_region)")
'Call doSqlDelete("delete from tbl_region_temp")
'
'
''adcndown.Execute ("INSERT INTO Tbl_customer_type_temp (N_Recordid, T_Type,D_updateddate ) IN '" + udtsourceInfo.strMasterPath + "' SELECT sector_table.rec_id, sector_table.sector,sector_table.D_Date FROM sector_table ")
'Call doSqlInsert("INSERT INTO Tbl_customer_type_temp (N_Recordid, T_Type,D_updateddate ) SELECT rec_id, sector,replace(convert(varchar(10),d_date,102),'.','-') FROM down...sector_table")
'Call doSqlInsert("insert into Tbl_customer_type(N_Recordid, T_Type,D_updateddate ) select N_Recordid, T_Type,D_updateddate from tbl_customer_type_temp where tbl_customer_type_temp.n_recordid not in(select Tbl_customer_type.n_recordid from tbl_customer_type)")
'Call doSqlUpdate("update tbl_customer_type set N_Recordid=b.N_Recordid, T_Type=b.T_Type,D_updateddate=b.D_updateddate from tbl_customer_type a,tbl_customer_type_temp b where a.n_recordid=b.n_recordid ")
'Call doSqlDelete("delete from Tbl_customer_type_temp")
'
''adcndown.Execute ("INSERT INTO Tbl_machine_type_temp IN '" + udtsourceInfo.strMasterPath + "' SELECT * FROM Tbl_machine_type ")
'Call doSqlInsert("INSERT INTO Tbl_machine_type_temp(d_updateddate,T_MType,N_recordid,t_flag) SELECT replace(convert(varchar(10),d_updateddate,102),'.','-'),T_MType,N_recordid,t_flag FROM down...Tbl_machine_type")
'Call doSqlInsert("insert into Tbl_machine_type select * from tbl_machine_type_temp where tbl_machine_type_temp.n_recordid not in(select Tbl_machine_type.n_recordid from tbl_machine_type)")
'ProgressBar.Value = ProgressBar.Value + 4
'Call doSqlUpdate("update tbl_machine_type set d_updateddate=b.d_updateddate,T_MType=b.T_MType,N_recordid=b.N_recordid,t_flag=b.t_flag from tbl_machine_type a,tbl_machine_type_temp b where a.n_recordid=b.n_recordid ")
'Call doSqlDelete("delete from Tbl_machine_type_temp")
'
''adcndown.Execute ("INSERT INTO Tbl_machine_model_temp IN '" + Trim(udtsourceInfo.strMasterPath) + "' SELECT * FROM Tbl_machine_model ")
'Call doSqlInsert("INSERT INTO Tbl_machine_model_temp(d_updateddate,t_machinemodelname,t_mtype,t_vendorname,t_flag,REP_CODE,OE_CLASS,n_recordid,t_sourceid) SELECT replace(convert(varchar(10),d_updateddate,102),'.','-'),t_machinemodelname,t_mtype,t_vendorname,t_flag,REP_CODE,OE_CLASS,n_recordid,t_sourceid FROM down...Tbl_machine_model")
'Call doSqlInsert("insert into Tbl_machine_model select * from tbl_machine_model_temp where tbl_machine_model_temp.n_recordid not in (select Tbl_machine_model.n_recordid from tbl_machine_model)")
'Call doSqlUpdate("update tbl_machine_model set d_updateddate=b.d_updateddate,t_machinemodelname=b.t_machinemodelname,t_mtype=b.t_mtype,t_vendorname=b.t_vendorname,t_flag=b.t_flag,REP_CODE=b.REP_CODE,OE_CLASS=b.OE_CLASS,n_recordid=b.n_recordid,t_sourceid=b.t_sourceid from tbl_machine_model a,tbl_machine_model_temp b where a.n_recordid=b.n_recordid ")
'Call doSqlDelete("delete from Tbl_machine_model_temp")
'ProgressBar.Value = ProgressBar.Value + 2
'
''adcndown.Execute ("INSERT INTO Tbl_Prob_Desc_Master_Temp IN '" + udtsourceInfo.strMasterPath + "' SELECT * FROM Tbl_Prob_Desc_Master ")
'Call doSqlInsert("INSERT INTO Tbl_Prob_Desc_Master_Temp(D_updateddate,N_RECORDID,N_Problem_Code,T_Problem_Desc) SELECT replace(convert(varchar(10),d_updateddate,102),'.','-'),N_RECORDID,N_Problem_Code,T_Problem_Desc FROM down...Tbl_Prob_Desc_Master")
'Call doSqlInsert("insert into Tbl_Prob_Desc_Master select * from Tbl_Prob_Desc_Master_Temp where Tbl_Prob_Desc_Master_Temp.n_recordid not in(select Tbl_Prob_Desc_Master.n_recordid from Tbl_Prob_Desc_Master)")
''Set rs = db.Execute("select count(*) from Tbl_Prob_Desc_Master_Temp where n_recordid in(select n_recordid from Tbl_Prob_Desc_Master)")
''If Val(rs.Fields(0)) > 0 Then
'    Call doSqlSelect("select * from Tbl_Prob_Desc_Master_Temp where n_recordid in(select n_recordid from Tbl_Prob_Desc_Master)", adrsprob)
'    If adrsprob.RecordCount > 0 Then
'        adrsprob.MoveFirst
'        While Not adrsprob.EOF
'            Call doSqlUpdate("update Tbl_Prob_Desc_Master set T_Problem_Desc='" & Trim(adrsprob!T_Problem_Desc) & "',T_sourceid='" & Trim(adrsprob!t_sourceid) & "',D_updateddate=" & glblDateConnect & adrsprob!D_updateddate & glblDateConnect & " where n_recordid=" & Trim(adrsprob!n_recordid) & " ")
'            adrsprob.MoveNext
'        Wend
'    End If
'Call doSqlDelete("delete from Tbl_Prob_Desc_Master_Temp")
'ProgressBar.Value = ProgressBar.Value + 2
''adcndown.Execute ("INSERT INTO Tbl_Cancel_Reason_Master_Temp IN '" + udtsourceInfo.strMasterPath + "' SELECT * FROM Tbl_Cancel_Reason_Master ")
'Call doSqlInsert("INSERT INTO Tbl_Cancel_Reason_Master_Temp(D_updateddate,N_RecordId,T_cancel_reason_code,T_cancel_desc) SELECT replace(convert(varchar(10),d_updateddate,102),'.','-'),N_RecordId,T_cancel_reason_code,T_cancel_desc FROM down...Tbl_Cancel_Reason_Master")
'Call doSqlInsert("insert into Tbl_Cancel_Reason_Master select * from Tbl_Cancel_Reason_Master_Temp where Tbl_Cancel_Reason_Master_Temp.n_recordid not in(select Tbl_Cancel_Reason_Master.n_recordid from Tbl_Cancel_Reason_Master)")
''Set rs = db.Execute("select count(*) from Tbl_Cancel_Reason_Master_Temp where n_recordid in(select n_recordid from Tbl_Cancel_Reason_Master)")
''If Val(rs.Fields(0)) > 0 Then
'
'    Call doSqlSelect("select * from Tbl_Cancel_Reason_Master_Temp where n_recordid in(select n_recordid from Tbl_Cancel_Reason_Master_Temp)", adrscancel)
'    If adrscancel.RecordCount > 0 Then
'        adrscancel.MoveFirst
'        While Not adrscancel.EOF
'            Call doSqlUpdate("update Tbl_Cancel_Reason_Master set T_cancel_desc='" & Trim(adrscancel!T_cancel_desc) & "',T_sourceid='" & Trim(adrscancel!t_sourceid) & "',D_updateddate=" & glblDateConnect & adrscancel!D_updateddate & glblDateConnect & " where n_recordid=" & Trim(adrscancel!n_recordid) & " ")
'            adrscancel.MoveNext
'        Wend
'    End If
''End If
'*********************NEWPGM ENDS**********************
Call doSqlUpdate("update tbl_installation_oldconfiguration set t_remarks=b.pend_reas,pend_reas=b.pend_reas,pend_cat=b.pend_cat from tbl_installation_oldconfiguration a,down...tbl_ins_region_update b where a.n_recordid=b.n_recordid and a.n_icconfigno=b.n_icconfigno and a.t_insflag='P'")

'Call doSqlDelete("delete from Tbl_Cancel_Reason_Master_Temp")
'
'
'
'Call doSqlDelete("delete from Tbl_MIS_Master")
''adcndown.Execute ("INSERT INTO Tbl_MIS_Master_temp IN '" + udtsourceInfo.strMasterPath + "' SELECT * FROM Tbl_MIS_Master ")
'Call doSqlInsert("INSERT INTO Tbl_MIS_Master_temp(N_RecordId,T_Person,T_Mailid,T_Type,T_Regioncode,T_Locationcode,D_updateddate,T_sourceid) SELECT N_RecordId,T_Person,T_Mailid,T_Type,T_Regioncode,T_Locationcode,replace(convert(varchar(10),d_updateddate,102),'.','-'),T_sourceid FROM down...Tbl_MIS_Master")
'Call doSqlInsert("insert into Tbl_MIS_Master select * from Tbl_MIS_Master_temp")
'Call doSqlUpdate("update tbl_mis_master set N_RecordId=b.N_RecordId,T_Person=b.T_Person,T_Mailid=b.T_Mailid,T_Type=b.T_Type,T_Regioncode=b.T_Regioncode,T_Locationcode=b.T_Locationcode,D_updateddate=b.D_updateddate,T_sourceid=b.T_sourceid from tbl_mis_master a,tbl_mis_master_temp b where a.n_recordid=b.n_recordid")
'Call doSqlDelete("delete from Tbl_MIS_Master_temp")
'
'Call doSqlInsert("INSERT INTO tbl_PMFrequency_temp(D_updateddate,T_PMFrequency,N_recordid) SELECT replace(convert(varchar(10),d_updateddate,102),'.','-'),T_PMFrequency,N_recordid FROM down...tbl_PMFrequency")
'Call doSqlInsert("insert into tbl_PMFrequency select * from tbl_PMFrequency_temp where tbl_PMFrequency_temp.n_recordid not in (select n_recordid from tbl_PMFrequency)")
'Call doSqlUpdate("update tbl_PMFrequency set tbl_PMFrequency.T_PMFrequency=b.T_PMFrequency,tbl_PMFrequency.T_sourceid=b.T_sourceid,tbl_PMFrequency.D_updateddate=b.D_updateddate from tbl_PMFrequency,tbl_PMFrequency_temp b  where tbl_PMFrequency.n_recordid=b.n_recordid and b.n_recordid in (select b.n_recordid from tbl_PMFrequency as b)")
'
'Call doSqlDelete("delete from tbl_PMFrequency_temp")
'
'Call doSqlInsert("INSERT INTO tbl_ServiceType_temp(D_updateddate,T_Servicetype,N_recordid) SELECT replace(convert(varchar(10),d_updateddate,102),'.','-'),T_Servicetype,N_recordid FROM down...tbl_ServiceType")
'Call doSqlInsert("insert into tbl_ServiceType select * from tbl_ServiceType_temp where tbl_ServiceType_temp.n_recordid not in (select n_recordid from tbl_ServiceType)")
'Call doSqlUpdate("update tbl_ServiceType set tbl_ServiceType.T_Servicetype=b.T_Servicetype,tbl_ServiceType.T_sourceid=b.T_sourceid,tbl_ServiceType.D_updateddate=b.D_updateddate from tbl_ServiceType,tbl_ServiceType_temp b where tbl_ServiceType.n_recordid=b.n_recordid and b.n_recordid in (select b.n_recordid from tbl_ServiceType as b)")
'
'Call doSqlDelete("delete from tbl_ServiceType_temp")

'Set rs = down.Execute("select source_id as srcid, installation_header as insthdr, installation_failure_header as instfihdr, installation_to_amc as insttoamc, amc_header as amcheader, customerdtls as cstdtls, locationdtls as ltdtls, areadtls as aedtls ,process_date as prosdate from transfer_details_calculated_by_ho_for_areas")
Set adrstransdet = adcndown.Execute("select source_id as srcid, installation_header as insthdr, installation_failure_header as instfihdr, amc_header as amcheader,pra_header as pra_header1,Pra_billing_header as Pra_billing_header1, customerdtls as cstdtls,callRegistration as CallRegistration1,cust_location as custloc,custname,custdept,Process_date as prosdate,custeng from transfer_details_calculated_by_ho_for_areas")

'---Newly Added by Bhuvanesh
'Set adrsinstmap = New ADODB.Recordset
'adrsinstmap.Open "select * from tbl_installation_master", adcndown, adOpenStatic
'If adrsinstmap.RecordCount > 0 Then
'    adrsinstmap.MoveFirst
'    Do While Not adrsinstmap.EOF
'        Call doSqlSelect("select n_recordid from tbl_installation_map where n_recordid=" & Trim(adrsinstmap!n_recordid) & "", adrschkinstmap)
'        If adrschkinstmap.RecordCount > 0 Then
'            '---insert it
'            Call doSqlDelete("delete from tbl_installation_map where n_recordid=" & Trim(adrschkinstmap!n_recordid) & "")
'            Call doSqlDelete("delete from tbl_installation_oldconfiguration_map where n_recordid=" & Trim(adrschkinstmap!n_recordid) & "")
'            Call doSqlDelete("delete from tbl_installation_sun_map where n_recordid=" & Trim(adrschkinstmap!n_recordid) & "")
'            Call doSqlInsert( _
'"insert into tbl_Installation_Map(commiteddate,D_BrOEDate,D_InstallDate,D_OEDate,D_updateddate,N_recordid,T_AreaCode,T_AreaName,T_BrOENo,T_Conv,T_CustCode,T_Custname,T_DeptCode,T_DeptName,T_ICNo,T_ICSNo,T_OENO,T_orgAreaCode,T_OriginatingAName,T_PMFrequency,t_pono,T_Remarks,T_resolution,T_response,T_SLARemarks,T_SLAType,T_sourceid,T_supAreaCode,T_SupportingANAme,T_year) select replace(convert(varchar(10),commiteddate,102),'.','-'),replace(convert(varchar(10),D_BrOEDate,102),'.','-'),replace(convert(varchar(10),D_InstallDate,102),'.','-'),replace(convert(varchar(10),D_OEDate,102),'.','-'),replace(convert(varchar(10),D_updateddate,102),'.','-'),N_recordid,T_AreaCode,T_AreaName,T_BrOENo,T_Conv,T_CustCode,T_Custname,T_DeptCode,T_DeptName,T_ICNo,T_ICSNo,T_OENO,T_orgAreaCode,T_OriginatingAName,T_PMFrequency,t_pono,T_Remarks,T_resolution,T_response,T_SLARemarks,T_SLAType,T_sourceid,T_supAreaCode,T_SupportingANAme,T_year from down...tbl_installation_master where n_recordid=" & Trim(adrsinstmap!n_recordid) & "")
'
'            Call doSqlInsert("insert into Tbl_Installation_OldConfiguration_Map select * from Tbl_Installation_OldConfiguration_Master IN '" + udtsourceInfo.strMasterPath + "' where n_recordid=" & Trim(adrsinstmap!n_recordid) & "")
'            Call doSqlInsert("insert into Tbl_Installation_Sun_Map select * from tbl_installation_sun_master in '" + udtsourceInfo.strMasterPath + "' where n_recordid=" & Trim(adrschkinstmap!n_recordid) & "")
'        Else
'            Call doSqlInsert("insert into tbl_Installation_Map select * from tbl_installation_master IN '" + udtsourceInfo.strMasterPath + "' where n_recordid=" & Trim(adrsinstmap!n_recordid) & "")
'            Call doSqlInsert("insert into Tbl_Installation_OldConfiguration_Map select * from Tbl_Installation_OldConfiguration_Master IN '" + udtsourceInfo.strMasterPath + "' where n_recordid=" & Trim(adrsinstmap!n_recordid) & "")
'            Call doSqlInsert("insert into Tbl_Installation_Sun_Map select * from tbl_installation_sun_master in '" + udtsourceInfo.strMasterPath + "' where n_recordid=" & Trim(adrschkinstmap!n_recordid) & "")
'        End If
'        adrsinstmap.MoveNext
'    Loop
'End If
'Certification
'Call doSqlInsert("INSERT INTO Tbl_Certification_temp(D_UpdatedDate,n_recordid,T_CertCode,T_Certification) SELECT replace(convert(varchar(10),d_updateddate,102),'.','-'),n_recordid,T_CertCode,T_Certification FROM down...Tbl_Certification")
'Call doSqlInsert("insert into Tbl_Certification select * from Tbl_Certification_temp where Tbl_Certification_temp.n_recordid not in (select n_recordid from Tbl_Certification)")
'Call doSqlUpdate("update Tbl_Certification set Tbl_Certification.T_Certification=b.T_Certification,Tbl_Certification.D_updateddate=b.D_updateddate from Tbl_Certification,Tbl_Certification_temp b where Tbl_Certification.T_CertCode=b.T_CertCode and b.T_CertCode in (select b.T_CertCode from Tbl_Certification as b)")
'
'Call doSqlDelete("delete from Tbl_Certification_temp")
'
''Engineer Certification
'Call doSqlInsert("INSERT INTO Tbl_engineer_Certification_temp(D_UpdatedDate,N_Recordid,T_CertCode) SELECT replace(convert(varchar(10),d_updateddate,102),'.','-'),N_Recordid,T_CertCode FROM down...Tbl_engineer_Certification")
'Call doSqlInsert("insert into Tbl_engineer_Certification select * from Tbl_engineer_Certification_temp where Tbl_engineer_Certification_temp.n_recordid not in (select n_recordid from Tbl_engineer_Certification)")
'Call doSqlUpdate("update Tbl_engineer_Certification set Tbl_engineer_Certification.T_CertCode=b.T_CertCode,Tbl_engineer_Certification.D_updateddate=b.D_updateddate from Tbl_engineer_Certification,Tbl_engineer_Certification_temp b where Tbl_engineer_Certification.N_Recordid=b.N_Recordid and b.N_Recordid in (select b.N_Recordid from Tbl_engineer_Certification as b)")
'
'Call doSqlDelete("delete from Tbl_engineer_Certification_temp")
'
''Engineer Skills
'Call doSqlInsert("INSERT INTO tbl_Engineer_SkillLvl_temp(D_UpdatedDate,N_Recordid,T_Skillcode) SELECT replace(convert(varchar(10),d_updateddate,102),'.','-'),N_Recordid,T_Skillcode FROM down...tbl_Engineer_SkillLvl")
'Call doSqlInsert("insert into tbl_Engineer_SkillLvl select * from tbl_Engineer_SkillLvl_temp where tbl_Engineer_SkillLvl_temp.n_recordid not in (select n_recordid from tbl_Engineer_SkillLvl)")
'Call doSqlUpdate("update tbl_Engineer_SkillLvl set tbl_Engineer_SkillLvl.T_Skillcode=b.T_Skillcode,tbl_Engineer_SkillLvl.D_updateddate=b.D_updateddate from tbl_Engineer_SkillLvl,tbl_Engineer_SkillLvl_temp b where tbl_Engineer_SkillLvl.N_Recordid=b.N_Recordid and b.N_Recordid in (select b.N_Recordid from tbl_Engineer_SkillLvl as b)")
'
'Call doSqlDelete("delete from tbl_Engineer_SkillLvl_temp")
'
''Skill master
'Call doSqlInsert("INSERT INTO tbl_SkillLvl_temp(D_UpdatedDate,n_recordid,T_Skillcode,T_SkillSet) SELECT replace(convert(varchar(10),d_updateddate,102),'.','-'),n_recordid,T_Skillcode,T_SkillSet FROM down...tbl_SkillLvl")
'Call doSqlInsert("insert into tbl_SkillLvl select * from tbl_SkillLvl_temp where tbl_SkillLvl_temp.n_recordid not in (select n_recordid from tbl_SkillLvl)")
'Call doSqlUpdate("update tbl_SkillLvl set tbl_SkillLvl.T_Skillcode=b.T_Skillcode,tbl_SkillLvl.T_SkillSet=b.T_SkillSet,tbl_SkillLvl.D_updateddate=b.D_updateddate from tbl_SkillLvl,tbl_SkillLvl_temp b where tbl_SkillLvl.N_Recordid=b.N_Recordid and b.N_Recordid in (select b.N_Recordid from tbl_SkillLvl as b)")
'
'Call doSqlDelete("delete from tbl_SkillLvl_temp")

'calender master
'Call doSqlDelete("delete from tbl_CalenderHoliday")
'Call doSqlDelete("delete from tbl_CalenderHoliday_temp")
'adcndown.Execute ("INSERT INTO tbl_CalenderHoliday_temp IN '" + udtsourceInfo.strMasterPath + "' SELECT * FROM tbl_CalenderHoliday")
'Call doSqlInsert("insert into tbl_CalenderHoliday select * from tbl_CalenderHoliday_temp")
'Call doSqlDelete("delete from tbl_CalenderHoliday_temp")
'------******---------------
'newly added on 10/Jul/2003
'Call doSqlInsert("INSERT INTO tbl_disparea_temp(D_updateddate,t_aname,n_recordid) SELECT replace(convert(varchar(10),d_updateddate,102),'.','-'),t_aname,n_recordid FROM down...tbl_disparea")
'Call doSqlInsert("insert into tbl_disparea select * from tbl_disparea_temp where n_recordid not in (select n_recordid from tbl_disparea)")
'Call doSqlUpdate("update tbl_disparea set tbl_disparea.T_AName=b.T_AName,tbl_disparea.T_sourceid=b.T_sourceid,tbl_disparea.D_updateddate=b.D_updateddate from tbl_disparea,tbl_disparea_temp b where tbl_disparea.n_recordid=b.n_recordid and b.n_recordid in (select b.n_recordid from tbl_disparea)")
'Call doSqlDelete("delete from tbl_disparea_temp")
'
srcid = adrstransdet!srcid
custdates = Format(adrstransdet!custeng, glblDateFormat)
insthdr = Format(adrstransdet!insthdr, glblDateFormat)

instfihdr = Format(adrstransdet!instfihdr, glblDateFormat)
amcheader = Format(adrstransdet!amcheader, glblDateFormat)
Pra_header1 = Format(adrstransdet!Pra_header1, glblDateFormat)
pra_billing_header1 = Format(adrstransdet!pra_billing_header1, glblDateFormat)
cstdtls = Format(adrstransdet!cstdtls, glblDateFormat)
CallRegistration1 = Format(adrstransdet!CallRegistration1, glblDateFormat)
prosdate = Format(adrstransdet!prosdate, glblDateFormat)
custloc = Format(adrstransdet!custloc, glblDateFormat)

'skilllvl1 = Format(adrstransdet!skilllvl, glblDateFormat)
'CERT1 = Format(adrstransdet!certification, glblDateFormat)
'ENGCERT1 = Format(adrstransdet!engcertification, glblDateFormat)
'ENGSKILL1 = Format(adrstransdet!Engineerskill, glblDateFormat)
If IsNull(adrstransdet!CustName) = False Then
    CUSTNAME1 = Format(adrstransdet!CustName, glblDateFormat)
End If
If IsNull(adrstransdet!custdept) = False Then
    CUSTDEPT1 = Format(adrstransdet!custdept, glblDateFormat)
End If

strsql = "update transfer_details_calculated_by_ho_for_areas set  " & _
       " custeng =" & glblDateConnect & custdates & glblDateConnect & ",installation_header =" & glblDateConnect & insthdr & glblDateConnect & "," & _
       " installation_failure_header = " & glblDateConnect & instfihdr & glblDateConnect & "," & _
       " amc_header = " & glblDateConnect & amcheader & glblDateConnect & "," & _
       " pra_header = " & glblDateConnect & Pra_header1 & glblDateConnect & "," & _
       " pra_billing_header =" & glblDateConnect & pra_billing_header1 & glblDateConnect & "," & _
       " customerdtls = " & glblDateConnect & cstdtls & glblDateConnect & "," & _
       " CallRegistration=" & glblDateConnect & CallRegistration1 & glblDateConnect & "," & _
       " cust_location=" & glblDateConnect & custloc & glblDateConnect & "," & _
       " process_date= " & glblDateConnect & prosdate & glblDateConnect & "," & _
       " custname= " & glblDateConnect & CUSTNAME1 & glblDateConnect & "," & _
       " custdept= " & glblDateConnect & CUSTDEPT1 & glblDateConnect & "" & _
       " where source_id = '" & Trim(udtsourceInfo.strSourceID) & "'"
       
Call doSqlUpdate(strsql)

'Call doSqlUpdate("update transfer_details_calculated_by_ho_for_areas set inst
'MsgBox "update transfer_details_calculated_by_ho_for_areas  set  installation_header = glbldateconnect" & insthdr & "glbldateconnect, installation_failure_header = glbldateconnect" && instfihdr & "glbldateconnect, amc_header = glbldateconnect" & amcheader & "glbldateconnect, pra_header = glbldateconnect" & Pra_header1 & "glbldateconnect, pra_Billing_header = glbldateconnect" & pra_billing_header1 & "glbldateconnect, customerdtls = glbldateconnect" & cstdtls & "glbldateconnect,callRegistration=glbldateconnect" & CallRegistration1 & "glbldateconnect,cust_location=glbldateconnect" & custloc & "glbldateconnect,process_date= glbldateconnect" & prosdate & "glbldateconnect where source_id = '" & srcid & "' "

Call doSqlSelect("select max(d_date)as cstmax from ho_customer", adrscustmax)
ProgressBar.Value = ProgressBar.Value + 2
If IsNull(adrscustmax!cstmax) = False Then cstmax = Format(adrscustmax!cstmax, glblDateFormat)

Call doSqlSelect("select max(d_updateddate)as vendormax from Tbl_vendor", adrsvendormax)
If IsNull(adrsvendormax!vendormax) = False Then vendormax = Format(adrsvendormax!vendormax, glblDateFormat)

Call doSqlSelect("select max(D_updateddate) as csttypemax from Tbl_customer_type", adrscsttypemax)
If IsNull(adrscsttypemax!csttypemax) = False Then csttypemax = Format(adrscsttypemax!csttypemax, glblDateFormat)

Call doSqlSelect("select max(d_updateddate) as typemax from Tbl_machine_type", adrstypemax)
If IsNull(adrstypemax!typemax) = False Then typemax = Format(adrstypemax!typemax, glblDateFormat)

Call doSqlSelect("select max(d_updateddate) as modelmax from Tbl_machine_model", adrsmodelmax)
If IsNull(Trim(adrsmodelmax!modelmax)) = False Then
    modelmax = Format(adrsmodelmax!modelmax, glblDateFormat)
End If
ProgressBar.Value = ProgressBar.Value + 2

Call doSqlSelect("select max(d_updateddate) as statemax from Tbl_state", adrsstatemax)
If IsNull(adrsstatemax!statemax) = False Then
    statemax = Format(adrsstatemax!statemax, glblDateFormat)
    Else
    statemax = DateAdd("y", 1, Format(statemax, glblDateFormat))
End If

Call doSqlSelect("select max(d_updateddate) as Engmax from Tbl_Engineer", adrsengmax)
If IsNull(adrsengmax!EngMax) = False Then
    EngMax = Format(adrsengmax!EngMax, glblDateFormat)
     Else
    EngMax = DateAdd("y", 1, Format(EngMax, glblDateFormat))
End If

Call doSqlSelect("select max(d_updateddate) as Engcertmax from tbl_Engineer_Certification", adrsengmax)
If IsNull(adrsengmax!EngcertMax) = False Then
    EngcertMax = Format(adrsengmax!EngcertMax, glblDateFormat)
     Else
    EngcertMax = DateAdd("y", 1, Format(EngcertMax, glblDateFormat))
End If

Call doSqlSelect("select max(d_updateddate) as Engskilltmax from tbl_Engineer_SkillLvl", adrsengmax)
If IsNull(adrsengmax!EngskilltMax) = False Then
    EngskillMax = Format(adrsengmax!EngskilltMax, glblDateFormat)
    Else
    EngskillMax = DateAdd("y", 1, Format(EngskillMax, glblDateFormat))
End If
Call doSqlSelect("select max(d_updateddate) as skilltmax from tbl_SkillLvl", adrsengmax)
If IsNull(adrsengmax!skilltmax) = False Then
    skillMax = Format(adrsengmax!skilltmax, glblDateFormat)
    Else
    skillMax = DateAdd("y", 1, Format(skillMax, glblDateFormat))
End If

Call doSqlSelect("select max(d_updateddate) as certtmax from tbl_Certification", adrsengmax)
If IsNull(adrsengmax!certtMax) = False Then
    certtMax = Format(adrsengmax!certtMax, glblDateFormat)
    Else
    certtMax = DateAdd("y", 1, Format(certtMax, glblDateFormat))
       
End If

Call doSqlSelect("select max(d_updateddate) as pmfreqtmax from tbl_PMFrequency", adrsengmax)
If IsNull(adrsengmax!pmfreqtMax) = False Then
    pmfreqtMax = Format(adrsengmax!pmfreqtMax, glblDateFormat)
    Else
    pmfreqtMax = DateAdd("y", 1, Format(pmfreqtMax, glblDateFormat))
End If

Call doSqlSelect("select max(d_updateddate) as sertype from tbl_ServiceType", adrsengmax)
If IsNull(adrsengmax!sertype) = False Then
    sertypetMax = Format(adrsengmax!sertype, glblDateFormat)
    Else
    sertypetMax = DateAdd("y", 1, Format(sertypetMax, glblDateFormat))
End If

Call doSqlSelect("select max(d_updateddate) as probmax from Tbl_Prob_Desc_Master", adrsprobmax)
If IsNull(adrsprobmax!probmax) = False Then
    probmax = Format(adrsprobmax!probmax, glblDateFormat)
    Else
    probmax = DateAdd("y", 1, Format(probmax, glblDateFormat))
End If

Call doSqlSelect("select max(d_updateddate) as cancelmax from Tbl_Cancel_Reason_Master", adrscancelmax)
If IsNull(adrscancelmax!cancelmax) = False Then
    cancelmax = Format(adrscancelmax!cancelmax, glblDateFormat)
    
    Else
    cancelmax = DateAdd("y", 1, Format(cancelmax, glblDateFormat))
End If
Call doSqlSelect("select max(d_updateddate) as areamax from tbl_area", adrsareamax)

If IsNull(adrsareamax!AreaMax) = False Then
   AreaMax = Format(adrsareamax!AreaMax, glblDateFormat)
   Else
   AreaMax = DateAdd("y", 1, Format(AreaMax, glblDateFormat))
End If
Call doSqlSelect("select * from tbl_Installation_Map", adrsinstmap)
If adrsinstmap.RecordCount > 0 Then
   Call doSqlSelect("select min(d_updateddate) as instmin from tbl_Installation_Map", adrsinstmap)
   instmin = Format(adrsinstmap!instmin, glblDateFormat)
Else
   Call doSqlSelect("select max(d_updateddate) as instmax from tbl_Installation", adrsinstmap)
   If IsNull(adrsinstmap!instmax) = False Then instmin = Format(adrsinstmap!instmax, glblDateFormat)
End If


ProgressBar.Value = ProgressBar.Value + 2

strsql = "update transferdetails_calculated_by_areas set customer = " & glblDateConnect & Trim(cstmax) & glblDateConnect & "," & _
       " sector = " & glblDateConnect & Trim(csttypemax) & glblDateConnect & ", engineer = " & glblDateConnect & Trim(EngMax) & glblDateConnect & "," & _
       " state = " & glblDateConnect & Trim(statemax) & glblDateConnect & ", p_type = " & glblDateConnect & Trim(typemax) & glblDateConnect & "," & _
       " p_make = " & glblDateConnect & Trim(vendormax) & glblDateConnect & ", p_model = " & glblDateConnect & Trim(modelmax) & glblDateConnect & "," & _
       " problem=" & glblDateConnect & Trim(probmax) & glblDateConnect & ",cancel=" & glblDateConnect & Trim(cancelmax) & glblDateConnect & ", " & _
       " skillset=" & glblDateConnect & Trim(skillMax) & glblDateConnect & "," & _
       " certification=" & glblDateConnect & Trim(certtMax) & glblDateConnect & "," & _
       " engskillset=" & glblDateConnect & Trim(EngskillMax) & glblDateConnect & "," & _
       " engcertification=" & glblDateConnect & Trim(EngcertMax) & glblDateConnect & "," & _
       " servicetype=" & glblDateConnect & Trim(sertypetMax) & glblDateConnect & "," & _
       " instheader= " & glblDateConnect & Trim(instmin) & glblDateConnect & "," & _
       " area=" & glblDateConnect & Trim(AreaMax) & glblDateConnect & "," & _
       " pmfreq=" & glblDateConnect & Trim(pmfreqtMax) & glblDateConnect & "" & _
       " where source_id = '" & Trim(udtsourceInfo.strSourceID) & "'"
Call doSqlUpdate(strsql)
'db.Close
adcndown.Close
Set adcndown = Nothing
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdprocess_Click()
shsignal.Visible = False
Label3.Visible = False
'On Error GoTo errorHand
Dim SourceFile
Dim DestinationFile
Dim localvar As String
Label1.Visible = False
localvar = MsgBox("Administrator should ensure that no other  service is performed in the CSMS package during the DATA TRANSFER. " & vbCrLf & _
                    vbCrLf & "NOTE:  " & vbCrLf & _
                    "*     DATA TRANSFER should be run only in the CSMS Server" & _
                    vbCrLf & vbCrLf & "*     Ensure that Download is performed before DATA TRANSFER    " & _
                    vbCrLf & vbCrLf & "Do You Want To Run The Process", vbYesNo + vbExclamation, "STOP OTHER SERVICES IN CSMS BEFORE PERFORMING DATA TRANSFER ")
'"Before doing PROCESS ensure that no User is Running the CSMS Application "
If localvar = vbYes Then
    shsignal.Visible = True
    Label3.Visible = True
    shsignal.FillColor = RGB(0, 256, 0)
    Label1.Visible = True
    Label1.Refresh
    cmdProcess.Enabled = False
    'db.Open "dsn=amctype", "", ""
    ProgressBar.Value = ProgressBar.Value + 10
    Call TempDel
    'db.Close
    Call masterrecords
   ' Call query
    Me.Refresh
    ProgressBar.Refresh
    ProgressBar.Value = ProgressBar.Max
    MsgBox "Process Completed"
    Unload frmafterdownload
    Exit Sub
Else
    Unload Me
    Exit Sub
End If
errorHand:
    If Err.Number = 73 Or Err.Number = 71 Then
         MsgBox " You Cannot run the PROCESS Only In CSMS Server"
         Exit Sub
    End If
    shsignal.FillColor = RGB(256, 0, 0)
    Dim kk
    kk = MsgBox("This Program Has Performed An Illegal Operation And Will Be Terminated" & vbCrLf & vbCrLf & "If The Problem Persists , Contact The Program vendor" & vbCrLf & vbCrLf & "Error No: " & Err.Number & vbCrLf & "Error Message: " & Err.Description, vbCritical, "Contact The Vendor")
End Sub

Private Sub Form_Activate()
'frmafterdownload.Left = 100
'frmafterdownload.Top = 100
shsignal.Visible = False
Label3.Visible = False
End Sub

Private Sub Form_Load()
'    Call doFormSettings(Me)
    cmdProcess.Enabled = True
    Label1.Visible = False
End Sub

Public Sub TempDel()
Call doSqlDelete("delete from ho_customer_temp")
Call doSqlDelete("delete from Tbl_Customer_Type_temp")
Call doSqlDelete("delete from Tbl_machine_model_temp")
Call doSqlDelete("delete from Tbl_machine_type_temp")
Call doSqlDelete("delete from Tbl_state_temp")
Call doSqlDelete("delete from Tbl_vendor_temp")
Call doSqlDelete("delete from Tbl_Engineer_temp")
Call doSqlDelete("delete from Tbl_Engineer_temp")
Call doSqlDelete("delete from Tbl_Area_temp")
Call doSqlDelete("delete from Tbl_Cancel_Reason_Master_Temp")
Call doSqlDelete("delete from Tbl_Prob_Desc_Master_Temp")
Call doSqlDelete("delete from Tbl_MIS_Master_Temp")
Call doSqlDelete("delete from tbl_Engineer_Certification_Temp")
Call doSqlDelete("delete from tbl_Engineer_SkillLvl_Temp")
Call doSqlDelete("delete from tbl_Certification_Temp")
Call doSqlDelete("delete from tbl_SkillLvl_temp")
Call doSqlDelete("delete from tbl_ServiceType_temp")
Call doSqlDelete("delete from tbl_PMFrequency_temp")
Call doSqlDelete("delete from tbl_region_temp")
End Sub





