VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmprocessb4upload 
   BorderStyle     =   0  'None
   ClientHeight    =   2805
   ClientLeft      =   1995
   ClientTop       =   7005
   ClientWidth     =   7200
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   OLEDropMode     =   1  'Manual
   ScaleHeight     =   4.948
   ScaleLeft       =   50
   ScaleMode       =   0  'User
   ScaleWidth      =   12.7
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      Height          =   1335
      Left            =   0
      TabIndex        =   2
      Top             =   480
      Width           =   6975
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
         Left            =   3810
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
         Left            =   960
         TabIndex        =   3
         Top             =   480
         Width           =   1595
      End
      Begin VB.Shape Shape1 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   1185
         Left            =   45
         Top             =   120
         Width           =   6915
      End
   End
   Begin MSComctlLib.ProgressBar ProgressBar 
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   2280
      Width           =   6855
      _ExtentX        =   12091
      _ExtentY        =   661
      _Version        =   393216
      Appearance      =   0
      Scrolling       =   1
   End
   Begin VB.Label lblFormHeading 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "DATA TRANSFER BEFORE UPLOAD"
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
      Top             =   1920
      Width           =   4845
   End
End
Attribute VB_Name = "frmprocessb4upload"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim adcnupload As New ADODB.Connection
'Dim db1 As New ADODB.Connection
Dim rs As New ADODB.Recordset
Dim rs1 As New ADODB.Recordset

Sub opentransmdb()
Set adcnupload = New ADODB.Connection
Set rs = New ADODB.Recordset
adcnupload.Open "dsn=upload", "", ""
'adcnupload.Execute ("delete from tbl_cus_places")
'adcnupload.Execute ("delete from Logfile_download")
'adcnupload.Execute ("delete from logfile_upload")
adcnupload.Execute ("delete from Pra_Billing")
adcnupload.Execute ("delete from Pra_details")
adcnupload.Execute ("delete from Pra_header")
adcnupload.Execute ("delete from tbl_amc_billing")
adcnupload.Execute ("delete from tbl_amc_Detail")
adcnupload.Execute ("delete from tbl_amc_Header")
adcnupload.Execute ("delete from tbl_calldetails")
adcnupload.Execute ("delete from Tbl_CallHeader")
adcnupload.Execute ("delete from Tbl_customer")
'adcnupload.Execute ("delete from tbl_del_log_file ")
adcnupload.Execute ("delete from Tbl_installation")
adcnupload.Execute ("delete from tbl_Installation_Sun")
'adcnupload.Execute ("delete from tbl_installation_failure")
adcnupload.Execute ("delete from Tbl_installation_oldconfiguration")
adcnupload.Execute ("delete from tbl_Amc_Sun")
adcnupload.Execute ("delete from tbl_custname")
adcnupload.Execute ("delete from tbl_custdept")
adcnupload.Execute ("delete from tbl_custarea")
adcnupload.Execute ("delete from transferdetails_calculated_by_areas")
adcnupload.Execute ("delete from Tbl_source")
adcnupload.Close
Me.Refresh
ProgressBar.Refresh
ProgressBar.Value = ProgressBar.Value + 20
ProgressBar.Refresh
End Sub
Sub records()
Dim custdates As Date
Dim installation_header As Date
Dim installation_failure_header As Date
Dim amc_header1 As Date
Dim Pra_header1 As Date
Dim pra_billing_header1 As Date
Dim customerdtls As Date
Dim CallRegistration1 As Date
Dim process_date As Date
Dim vendormax As Date
Dim typemax As Date
Dim modelmax As Date
Dim statemax As Date
Dim regionmax As Date
Dim countrymax As Date
Dim csttypemax As Date
Dim ProcessDate As Date
Dim cusloc As Date
Dim sourceid As String
Dim count1
Dim strsql As String
Dim CUSTNAME1 As Date
Dim custarea1 As Date
Dim CUSTDEPT1 As Date
Dim BUDGET As Date
Dim srcid As String
Dim adrstransdet As New ADODB.Recordset
Dim adrsuploadpath As New ADODB.Recordset
Set adcnupload = New ADODB.Connection
Dim cert_date As Date
'Set rs = New ADODB.Recordset
'db.Open "dsn=amctype", "", ""
adcnupload.Open "dsn=upload", "", ""

adcnDb.Execute "update tbl_amc_sun set d_amcexpirydate='2001-01-01' where d_amcexpirydate=''"

adcnDb.Execute "UPDATE Tbl_Amc_Header_Ho SET d_updateddate = '" & Format(Now(), "yyyy-MM-dd") & "' " & _
"from Tbl_Amc_Header_Ho AS a, Tbl_Amc_Detail_Ho AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid And a.T_conflag='N' And b.T_MachineModel=c.n_recordid And b.T_SupportingAreaCode=d.t_sourceid And c.t_vendorname In ('SUN','CISCO','Apple','Novell') And (b.divi Is Null Or b.divi='');"

adcnDb.Execute "UPDATE Tbl_Amc_Detail_Ho SET divi = 'ESD' " & _
"from Tbl_Amc_Header_Ho AS a, Tbl_Amc_Detail_Ho AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid And a.T_conflag='N' And b.T_MachineModel=c.n_recordid And b.T_SupportingAreaCode=d.t_sourceid And c.t_vendorname In ('SUN','CISCO','Apple','Novell') And (b.divi Is Null Or b.divi='');"
''''''''
adcnDb.Execute "UPDATE Tbl_Amc_Header_Ho SET d_updateddate = '" & Format(Now(), "yyyy-MM-dd") & "' " & _
"from Tbl_Amc_Header_Ho AS a, Tbl_Amc_Detail_Ho AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid And a.T_conflag='N' And b.T_MachineModel=c.n_recordid And b.T_SupportingAreaCode=d.t_sourceid And c.t_machinemodelname In ('Router','VOIP','Sonicwall','RISC') And (b.divi Is Null Or b.divi='');"

adcnDb.Execute "UPDATE Tbl_Amc_Detail_Ho SET divi = 'ESD' " & _
"from Tbl_Amc_Header_Ho AS a, Tbl_Amc_Detail_Ho AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid And a.T_conflag='N' And b.T_MachineModel=c.n_recordid And b.T_SupportingAreaCode=d.t_sourceid And c.t_machinemodelname In ('Router','VOIP','Sonicwall','RISC') And (b.divi Is Null Or b.divi='');"
''''''''
adcnDb.Execute "UPDATE Tbl_Amc_Header_Ho SET d_updateddate = '" & Format(Now, "yyyy-MM-dd") & "' " & _
"from Tbl_Amc_Header_Ho AS a, Tbl_Amc_Detail_Ho AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid And a.T_conflag='N' And b.T_MachineModel=c.n_recordid And b.T_SupportingAreaCode=d.t_sourceid And c.t_mtype In ('Storage','Software') And (b.divi Is Null Or b.divi='');"

adcnDb.Execute "UPDATE Tbl_Amc_Detail_Ho SET divi = 'ESD' " & _
"from Tbl_Amc_Header_Ho AS a, Tbl_Amc_Detail_Ho AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid And a.T_conflag='N' And b.T_MachineModel=c.n_recordid And b.T_SupportingAreaCode=d.t_sourceid And c.t_mtype In ('Storage','Software') And (b.divi Is Null Or b.divi='');"
''''''''
adcnDb.Execute "UPDATE Tbl_Amc_Header_Ho SET d_updateddate = '" & Format(Now, "yyyy-MM-dd") & "' " & _
"from Tbl_Amc_Header_Ho AS a, Tbl_Amc_Detail_Ho AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid And a.T_conflag='N' And b.T_MachineModel=c.n_recordid And b.T_SupportingAreaCode=d.t_sourceid And (b.divi Is Null Or b.divi='');"

adcnDb.Execute "UPDATE Tbl_Amc_Detail_Ho SET divi = 'GSD' " & _
"from Tbl_Amc_Header_Ho AS a, Tbl_Amc_Detail_Ho AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid And a.T_conflag='N' And b.T_MachineModel=c.n_recordid And b.T_SupportingAreaCode=d.t_sourceid And (b.divi Is Null Or b.divi='');"
''''''''
adcnDb.Execute "UPDATE Tbl_installation SET d_updateddate = '" & Format(Now, "yyyy-MM-dd") & "' " & _
"from Tbl_installation AS a, Tbl_installation_OldConfiguration AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid and b.D_WarrantyEndDate>'2008-04-01' And b.T_conflag='N' And b.T_MachineModel=c.n_recordid And a.T_supAreaCode=d.t_sourceid And c.t_vendorname In ('SUN','CISCO','Apple','Novell') and (b.divi Is Null Or b.divi='');"

adcnDb.Execute "UPDATE Tbl_installation_OldConfiguration SET divi = 'ESD' " & _
"from Tbl_installation AS a, Tbl_installation_OldConfiguration AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid and b.D_WarrantyEndDate>'2008-04-01' And b.T_conflag='N' And b.T_MachineModel=c.n_recordid And a.T_supAreaCode=d.t_sourceid And c.t_vendorname In ('SUN','CISCO','Apple','Novell') and (b.divi Is Null Or b.divi='');"
''''''''
adcnDb.Execute "UPDATE Tbl_installation SET d_updateddate = '" & Format(Now, "yyyy-MM-dd") & "' " & _
"from Tbl_installation AS a, Tbl_installation_OldConfiguration AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid and b.D_WarrantyEndDate>'2008-04-01' And b.T_conflag='N' And b.T_MachineModel=c.n_recordid And a.T_supAreaCode=d.t_sourceid And c.t_machinemodelname In ('Router','VOIP','Sonicwall','RISC') And (b.divi Is Null Or b.divi='');"

adcnDb.Execute "UPDATE Tbl_installation_OldConfiguration SET divi = 'ESD' " & _
"from Tbl_installation AS a, Tbl_installation_OldConfiguration AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid and b.D_WarrantyEndDate>'2008-04-01' And b.T_conflag='N' And b.T_MachineModel=c.n_recordid And a.T_supAreaCode=d.t_sourceid And c.t_machinemodelname In ('Router','VOIP','Sonicwall','RISC') And (b.divi Is Null Or b.divi='');"
''''''''
adcnDb.Execute "UPDATE Tbl_installation SET d_updateddate = '" & Format(Now, "yyyy-MM-dd") & "' " & _
"from Tbl_installation AS a, Tbl_installation_OldConfiguration AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid and b.D_WarrantyEndDate>'2008-04-01' And b.T_conflag='N' And b.T_MachineModel=c.n_recordid And a.T_supAreaCode=d.t_sourceid And c.t_mtype In ('Storage','Software') And (b.divi Is Null Or b.divi='');"

adcnDb.Execute "UPDATE Tbl_installation_OldConfiguration SET divi = 'ESD' " & _
"from Tbl_installation AS a, Tbl_installation_OldConfiguration AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid and b.D_WarrantyEndDate>'2008-04-01' And b.T_conflag='N' And b.T_MachineModel=c.n_recordid And a.T_supAreaCode=d.t_sourceid And c.t_mtype In ('Storage','Software') And (b.divi Is Null Or b.divi='');"
''''''''
adcnDb.Execute "UPDATE Tbl_installation SET d_updateddate = '" & Format(Now, "yyyy-MM-dd") & "' " & _
"from Tbl_installation AS a, Tbl_installation_OldConfiguration AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid and b.D_WarrantyEndDate>'2008-04-01' And b.T_conflag='N' And b.T_MachineModel=c.n_recordid And a.T_supAreaCode=d.t_sourceid And (b.divi Is Null Or b.divi='');"

adcnDb.Execute "UPDATE Tbl_installation_OldConfiguration SET divi = 'GSD' " & _
"from Tbl_installation AS a, Tbl_installation_OldConfiguration AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid and b.D_WarrantyEndDate>'2008-04-01' And b.T_conflag='N' And b.T_MachineModel=c.n_recordid And a.T_supAreaCode=d.t_sourceid And (b.divi Is Null Or b.divi='');"
''''''''
adcnDb.Execute "UPDATE Tbl_installation SET d_updateddate = '" & Format(Now, "yyyy-MM-dd") & "' " & _
"from Tbl_installation AS a, Tbl_installation_OldConfiguration AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid and b.t_insflag='P' And b.T_conflag='N' And b.T_MachineModel=c.n_recordid And a.T_supAreaCode=d.t_sourceid And c.t_vendorname In ('SUN','CISCO','Apple','Novell') and (b.divi Is Null Or b.divi='');"

adcnDb.Execute "UPDATE Tbl_installation_OldConfiguration SET divi = 'ESD' " & _
"from Tbl_installation AS a, Tbl_installation_OldConfiguration AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid and b.t_insflag='P' And b.T_conflag='N' And b.T_MachineModel=c.n_recordid And a.T_supAreaCode=d.t_sourceid And c.t_vendorname In ('SUN','CISCO','Apple','Novell') and (b.divi Is Null Or b.divi='');"
''''''''
adcnDb.Execute "UPDATE Tbl_installation SET d_updateddate = '" & Format(Now, "yyyy-MM-dd") & "' " & _
"from Tbl_installation AS a, Tbl_installation_OldConfiguration AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid and b.t_insflag='P' And b.T_conflag='N' And b.T_MachineModel=c.n_recordid And a.T_supAreaCode=d.t_sourceid And c.t_machinemodelname In ('Router','VOIP','Sonicwall','RISC') And (b.divi Is Null Or b.divi='');"

adcnDb.Execute "UPDATE Tbl_installation_OldConfiguration SET divi = 'ESD' " & _
"from Tbl_installation AS a, Tbl_installation_OldConfiguration AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid and b.t_insflag='P' And b.T_conflag='N' And b.T_MachineModel=c.n_recordid And a.T_supAreaCode=d.t_sourceid And c.t_machinemodelname In ('Router','VOIP','Sonicwall','RISC') And (b.divi Is Null Or b.divi='');"
''''''''
adcnDb.Execute "UPDATE Tbl_installation SET d_updateddate = '" & Format(Now, "yyyy-MM-dd") & "' " & _
"from Tbl_installation AS a, Tbl_installation_OldConfiguration AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid and b.t_insflag='P' And b.T_conflag='N' And b.T_MachineModel=c.n_recordid And a.T_supAreaCode=d.t_sourceid And c.t_mtype In ('Storage','Software') And (b.divi Is Null Or b.divi='');"

adcnDb.Execute "UPDATE Tbl_installation_OldConfiguration SET divi = 'ESD' " & _
"from Tbl_installation AS a, Tbl_installation_OldConfiguration AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid and b.t_insflag='P' And b.T_conflag='N' And b.T_MachineModel=c.n_recordid And a.T_supAreaCode=d.t_sourceid And c.t_mtype In ('Storage','Software') And (b.divi Is Null Or b.divi='');"
''''''''
adcnDb.Execute "UPDATE Tbl_installation SET d_updateddate = '" & Format(Now, "yyyy-MM-dd") & "' " & _
"from Tbl_installation AS a, Tbl_installation_OldConfiguration AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid and b.t_insflag='P' And b.T_conflag='N' And b.T_MachineModel=c.n_recordid And a.T_supAreaCode=d.t_sourceid And (b.divi Is Null Or b.divi='');"

adcnDb.Execute "UPDATE Tbl_installation_OldConfiguration SET divi = 'GSD' " & _
"from Tbl_installation AS a, Tbl_installation_OldConfiguration AS b, Tbl_machine_model AS c, tbl_area AS d WHERE a.n_recordid=b.n_recordid and b.t_insflag='P' And b.T_conflag='N' And b.T_MachineModel=c.n_recordid And a.T_supAreaCode=d.t_sourceid And (b.divi Is Null Or b.divi='');"
''''''''

adcnDb.Execute " update a set t_verti_code = b.t_verti_code from tbl_custname as a inner join tbl_vertical as b on a.T_Vertical = b.t_verti_desc  where a.t_verti_code is NULL and a.T_Vertical <> ''"


'budget as budget1,
Call doSqlSelect("select custeng as custdt,installation_header as installation_header1 , installation_failure_header as  installation_failure_header1,amc_header as amc_header1, pra_header as Pra_header1 ,pra_billing_header as pra_billing_header1,customerdtls as customerdtls1,CallRegistration as CallRegistration1,Cust_Location as cusloc,custname as custname1,custdept as custdept1,process_date as Process_Date1,budget as budget1 from transfer_details_calculated_by_ho_for_areas", adrstransdet)

custdates = Format(adrstransdet!custdt, glblDateFormat)
installation_header = Format(adrstransdet!installation_header1, glblDateFormat)
installation_failure_header = Format(adrstransdet!installation_failure_header1, glblDateFormat)
amc_header1 = Format(adrstransdet!amc_header1, glblDateFormat)
Pra_header1 = Format(adrstransdet!Pra_header1, glblDateFormat)
pra_billing_header1 = Format(adrstransdet!pra_billing_header1, glblDateFormat)
customerdtls = Format(adrstransdet!customerdtls1, glblDateFormat)
CallRegistration1 = Format(adrstransdet!CallRegistration1, glblDateFormat)
If Not IsNull(adrstransdet!CUSTNAME1) Then
    CUSTNAME1 = Format(adrstransdet!CUSTNAME1, glblDateFormat)
End If
If Not IsNull(adrstransdet!cusloc) Then
    custarea1 = Format(adrstransdet!cusloc, glblDateFormat)
End If
If Not IsNull(adrstransdet!CUSTDEPT1) Then
    CUSTDEPT1 = Format(adrstransdet!CUSTDEPT1, glblDateFormat)
End If

If Not IsNull(adrstransdet!budget1) Then
    BUDGET = Format(adrstransdet!budget1, glblDateFormat)
End If
process_date = Format(adrstransdet!process_date1, glblDateFormat)
cusloc = Format(adrstransdet!cusloc, glblDateFormat)
'certification
'cert_date=format(
'Call doSqlSelect("select T_uploadpath as sourceid from Tbl_source", adrsuploadpath)

'sourceid= rs!sourceid
Call doSqlInsert("INSERT INTO up...tbl_cust_eng(pkid,contno,engname,engcode,empcode,location,updt) SELECT pkid,contno,engname,engcode,empcode,location,convert(varchar(2),substring(updt,9,10))+'/'+substring(datename(m,updt),1,3)+'/'+substring(convert(varchar(5),year(updt)),3,4) " & _
"FROM tbl_cust_eng where updt" & _
" >= " & glblDateConnect & custdates & glblDateConnect & "")

'Call doSqlInsert("INSERT INTO HOCSMSUP.HOCSMS.DBO.tbl_cust_eng(pkid,contno,engname,engcode,empcode,location,updt) SELECT pkid,contno,engname,engcode,empcode,location,convert(varchar(2),substring(updt,9,10))+'/'+substring(datename(m,updt),1,3)+'/'+substring(convert(varchar(5),year(updt)),3,4) " & _
'"FROM tbl_cust_eng where updt" & _
'" >= " & glblDateConnect & custdates & glblDateConnect & "")


Call doSqlInsert("INSERT INTO up...Tbl_Customer(N_recordID,T_CustCode,ho_custcode,T_CustName,T_CustName_First,T_Type,T_AreaCode,T_DeptCode,T_CustAdd1,T_CustAdd2,T_Place,T_City,N_Pin,T_StateName,N_Phone1,N_Phone2,N_Fax,T_Cell,T_Pager,T_Email,T_WebAdd,T_ContactPerson1,T_Designation1,T_ContactPerson2,T_Designation2,T_Landmark,T_LSTNO,T_CSTNO,T_AName,T_Active_Or_Passive,T_CustClassification,T_sourceid,T_usercontrolid,d_updateddate,pwd,T_Activestatus) SELECT N_recordID,T_CustCode,ho_custcode,T_CustName,T_CustName_First,T_Type,T_AreaCode,T_DeptCode,T_CustAdd1,T_CustAdd2,T_Place,T_City,N_Pin,T_StateName,N_Phone1,N_Phone2,N_Fax,T_Cell,T_Pager,T_Email,T_WebAdd,T_ContactPerson1,T_Designation1,T_ContactPerson2,T_Designation2,T_Landmark,T_LSTNO,T_CSTNO,T_AName,T_Active_Or_Passive,T_CustClassification,T_sourceid,T_usercontrolid,convert(varchar(2),substring(d_updateddate,9,10))+'/'+substring(datename(m,d_updateddate),1,3)+'/'+substring(convert(varchar(5),year(d_updateddate)),3,4),pwd,T_Activestatus " & _
"FROM Tbl_Customer where d_updateddate" & _
" >= " & glblDateConnect & customerdtls & glblDateConnect & "")

'Call doSqlInsert("INSERT INTO HOCSMSUP.HOCSMS.DBO.Tbl_Customer(N_recordID,T_CustCode,ho_custcode,T_CustName,T_CustName_First,T_Type,T_AreaCode,T_DeptCode,T_CustAdd1,T_CustAdd2,T_Place,T_City,N_Pin,T_StateName,N_Phone1,N_Phone2,N_Fax,T_Cell,T_Pager,T_Email,T_WebAdd,T_ContactPerson1,T_Designation1,T_ContactPerson2,T_Designation2,T_Landmark,T_LSTNO,T_CSTNO,T_AName,T_Active_Or_Passive,T_CustClassification,T_sourceid,T_usercontrolid,d_updateddate,pwd,T_Activestatus) SELECT N_recordID,T_CustCode,ho_custcode,T_CustName,T_CustName_First,T_Type,T_AreaCode,T_DeptCode,T_CustAdd1,T_CustAdd2,T_Place,T_City,N_Pin,T_StateName,N_Phone1,N_Phone2,N_Fax,T_Cell,T_Pager,T_Email,T_WebAdd,T_ContactPerson1,T_Designation1,T_ContactPerson2,T_Designation2,T_Landmark,T_LSTNO,T_CSTNO,T_AName,T_Active_Or_Passive,T_CustClassification,T_sourceid,T_usercontrolid,convert(varchar(2),substring(d_updateddate,9,10))+'/'+substring(datename(m,d_updateddate),1,3)+'/'+substring(convert(varchar(5),year(d_updateddate)),3,4),pwd,T_Activestatus " & _
'"FROM Tbl_Customer where d_updateddate" & _
'" >= " & glblDateConnect & customerdtls & glblDateConnect & "")

'old Call doSqlInsert("INSERT INTO up...Tbl_Custname(n_recordid,T_CustCode,ho_custcode,T_CustName,T_sourceid,T_usercontrolid,d_updateddate,T_Activestatus) SELECT n_recordid,T_CustCode,ho_custcode,T_CustName,T_sourceid,T_usercontrolid,convert(varchar(2),substring(d_updateddate,9,10))+'/'+substring(datename(m,d_updateddate),1,3)+'/'+substring(convert(varchar(5),year(d_updateddate)),3,4),T_Activestatus FROM Tbl_Custname where d_updateddate >= " & glblDateConnect & CUSTNAME1 & glblDateConnect & "")
Call doSqlInsert("INSERT INTO up...Tbl_Custname(n_recordid,T_CustCode,ho_custcode,T_CustName,T_sourceid,T_usercontrolid,d_updateddate,T_Activestatus,t_verti_code) SELECT n_recordid,T_CustCode,ho_custcode,T_CustName,T_sourceid,T_usercontrolid,convert(varchar(2),substring(d_updateddate,9,10))+'/'+substring(datename(m,d_updateddate),1,3)+'/'+substring(convert(varchar(5),year(d_updateddate)),3,4),T_Activestatus,t_verti_code FROM Tbl_Custname where d_updateddate >= " & glblDateConnect & CUSTNAME1 & glblDateConnect & "")

'Call doSqlInsert("INSERT INTO HOCSMSUP.HOCSMS.DBO.Tbl_Custname(n_recordid,T_CustCode,ho_custcode,T_CustName,T_sourceid,T_usercontrolid,d_updateddate,T_Activestatus) SELECT n_recordid,T_CustCode,ho_custcode,T_CustName,T_sourceid,T_usercontrolid,convert(varchar(2),substring(d_updateddate,9,10))+'/'+substring(datename(m,d_updateddate),1,3)+'/'+substring(convert(varchar(5),year(d_updateddate)),3,4),T_Activestatus FROM Tbl_Custname where d_updateddate >= " & glblDateConnect & CUSTNAME1 & glblDateConnect & "")

'to be added tbl_custarea
Call doSqlInsert("INSERT INTO up...Tbl_Custarea(n_recordid,T_AreaCode,T_AreaName,T_Location,T_AmCode,T_CityFlag,T_sourceid,T_usercontrolid,d_updateddate,T_Activestatus) SELECT n_recordid,T_AreaCode,T_AreaName,T_Location,T_AmCode,T_CityFlag,T_sourceid,T_usercontrolid,convert(varchar(2),substring(d_updateddate,9,10))+'/'+substring(datename(m,d_updateddate),1,3)+'/'+substring(convert(varchar(5),year(d_updateddate)),3,4),T_Activestatus FROM Tbl_Custarea where d_updateddate >= " & glblDateConnect & custarea1 & glblDateConnect & "")

'Call doSqlInsert("INSERT INTO HOCSMSUP.HOCSMS.DBO.Tbl_Custarea(n_recordid,T_AreaCode,T_AreaName,T_Location,T_AmCode,T_CityFlag,T_sourceid,T_usercontrolid,d_updateddate,T_Activestatus) SELECT n_recordid,T_AreaCode,T_AreaName,T_Location,T_AmCode,T_CityFlag,T_sourceid,T_usercontrolid,convert(varchar(2),substring(d_updateddate,9,10))+'/'+substring(datename(m,d_updateddate),1,3)+'/'+substring(convert(varchar(5),year(d_updateddate)),3,4),T_Activestatus FROM Tbl_Custarea where d_updateddate >= " & glblDateConnect & custarea1 & glblDateConnect & "")

'Set rs = db.Execute("INSERT INTO Tbl_Cus_Places IN '" + sourceid + "'SELECT * FROM Tbl_Cus_Places where d_updateddate >= #  " & cusloc & " # ")
'to be added tbl_custdept
Call doSqlInsert("INSERT INTO up...Tbl_Custdept(n_recordid,T_DeptCode,T_DeptName,T_sourceid,T_usercontrolid,d_updateddate,T_Activestatus) SELECT n_recordid,T_DeptCode,T_DeptName,T_sourceid,T_usercontrolid,convert(varchar(2),substring(d_updateddate,9,10))+'/'+substring(datename(m,d_updateddate),1,3)+'/'+substring(convert(varchar(5),year(d_updateddate)),3,4),T_Activestatus FROM Tbl_Custdept where d_updateddate >= " & glblDateConnect & CUSTDEPT1 & glblDateConnect & "")
Call doSqlInsert("INSERT INTO up...Tbl_budget(n_recordid,t_amccontractnumber,t_res_cnt,t_res_cost,n_bud_per) SELECT a.n_recordid,a.t_amccontractnumber,t_res_cnt,t_res_cost,Round(100 - (((a.t_del_mgmt_cost+a.t_lc_cost+a.t_penalty_cost+a.t_fin_cost+a.t_res_cost+a.t_spare_cost+a.t_site_cost+a.t_non_re_cost+a.t_shared_cost+a.t_b2b_cost+a.t_convey_cost+a.t_other_exp+a.t_acco_cost+a.t_commu_cost+a.t_admin_cost) / b.n_base_cpy) * 100), 2) as budper FROM Tbl_budget as a inner join tbl_amc_header_ho as b on a.t_amccontractnumber = b.t_amccontractnumber and a.d_updateddate >= " & glblDateConnect & BUDGET & glblDateConnect & "")
'Call doSqlInsert("INSERT INTO up...Tbl_budget(n_recordid,t_amccontractnumber,t_res_cnt,t_res_cost) SELECT n_recordid,t_amccontractnumber,t_res_cnt,t_res_cost FROM Tbl_budget where d_updateddate >= " & glblDateConnect & BUDGET & glblDateConnect & "")
'Call doSqlInsert("INSERT INTO up...Tbl_budget(t_amccontractnumber,t_res_cnt,t_res_cost,t_spare_cost,t_site_cost,t_non_re_cost,t_shared_cost,t_b2b_cost,t_convey_cost,t_other_exp,t_del_mgmt,t_del_mgmt_per,t_fin_cost,t_del_mgmt_cost,t_penalty_cost,t_lc_cost,d_updateddate) SELECT t_amccontractnumber,t_res_cnt,t_res_cost,t_spare_cost,t_site_cost,t_non_re_cost,t_shared_cost,t_b2b_cost,t_convey_cost,t_other_exp,t_del_mgmt,t_del_mgmt_per,t_fin_cost,t_del_mgmt_cost,t_penalty_cost,t_lc_cost,convert(varchar(2),substring(d_updateddate,9,10))+'/'+substring(datename(m,d_updateddate),1,3)+'/'+substring(convert(varchar(5),year(d_updateddate)),3,4),T_Activestatus FROM Tbl_budget where d_updateddate >= " & glblDateConnect & BUDGET & glblDateConnect & "")

'Call doSqlInsert("INSERT INTO HOCSMSUP.HOCSMS.DBO.Tbl_Custdept(n_recordid,T_DeptCode,T_DeptName,T_sourceid,T_usercontrolid,d_updateddate,T_Activestatus) SELECT n_recordid,T_DeptCode,T_DeptName,T_sourceid,T_usercontrolid,convert(varchar(2),substring(d_updateddate,9,10))+'/'+substring(datename(m,d_updateddate),1,3)+'/'+substring(convert(varchar(5),year(d_updateddate)),3,4),T_Activestatus FROM Tbl_Custdept where d_updateddate >= " & glblDateConnect & CUSTDEPT1 & glblDateConnect & "")


Call doSqlInsert("INSERT INTO up...Tbl_installation(chdfull,commiteddate,D_BrOEDate,D_InstallDate,D_OEDate,D_updateddate,N_recordid,T_AreaCode,T_AreaName,T_BrOENo,T_Conv,T_CustCode,T_Custname,T_DeptCode,T_DeptName,T_ICNo,T_ICSNo,T_OENO,T_orgAreaCode,T_OriginatingAName,T_PMFrequency,t_pono,T_Remarks,T_resolution,T_response,T_SLARemarks,T_SLAType,T_sourceid,T_Status,T_supAreaCode,T_SupportingANAme,T_year) SELECT  chdfull,convert(varchar(2),substring(commiteddate,9,10))+'/'+substring(datename(m,commiteddate),1,3)+'/'+substring(convert(varchar(5),year(commiteddate)),3,4),convert(varchar(2),substring(D_BrOEDate,9,10))+'/'+substring(datename(m,D_BrOEDate),1,3)+'/'+substring(convert(varchar(5),year(D_BrOEDate)),3,4),convert(varchar(2),substring(D_InstallDate,9,10))+'/'+substring(datename(m,D_InstallDate),1,3)+'/'+substring(convert(varchar(5),year(D_InstallDate)),3,4),convert(varchar(2),substring(D_OEDate,9,10))+'/'+substring(datename(m,D_OEDate),1,3)+'/'+substring(convert(varchar(5),year(D_OEDate)),3,4)," & _
"convert(varchar(2),substring(d_updateddate,9,10))+'/'+substring(datename(m,d_updateddate),1,3)+'/'+substring(convert(varchar(5),year(d_updateddate)),3,4),N_recordid,T_AreaCode,T_AreaName,T_BrOENo,T_Conv,T_CustCode,T_Custname,T_DeptCode,T_DeptName,T_ICNo,T_ICSNo,T_OENO,T_orgAreaCode,T_OriginatingAName,T_PMFrequency,t_pono,T_Remarks,T_resolution,T_response,T_SLARemarks,T_SLAType,T_sourceid,T_Status,T_supAreaCode,T_SupportingANAme,T_year from Tbl_installation where Tbl_installation.d_updateddate >= " & glblDateConnect & installation_header & glblDateConnect & " ")

'Call doSqlInsert("INSERT INTO HOCSMSUP.HOCSMS.DBO. " & _
'"Tbl_installation(chdfull,commiteddate,D_BrOEDate,D_InstallDate,D_OEDate,D_updateddate,N_recordid,T_AreaCode,T_AreaName,T_BrOENo,T_Conv,T_CustCode,T_Custname,T_DeptCode,T_DeptName,T_ICNo,T_ICSNo,T_OENO,T_orgAreaCode,T_OriginatingAName,T_PMFrequency,t_pono,T_Remarks,T_resolution,T_response,T_SLARemarks,T_SLAType,T_sourceid,T_Status,T_supAreaCode,T_SupportingANAme,T_year) SELECT  chdfull,convert(varchar(2),substring(commiteddate,9,10))+'/'+substring(datename(m,commiteddate),1,3)+'/'+substring(convert(varchar(5),year(commiteddate)),3,4),convert(varchar(2),substring(D_BrOEDate,9,10))+'/'+substring(datename(m,D_BrOEDate),1,3)+'/'+substring(convert(varchar(5),year(D_BrOEDate)),3,4),convert(varchar(2),substring(D_InstallDate,9,10))+'/'+substring(datename(m,D_InstallDate),1,3)+'/'+substring(convert(varchar(5),year(D_InstallDate)),3,4),convert(varchar(2),substring(D_OEDate,9,10))+'/'+substring(datename(m,D_OEDate),1,3)+'/'+substring(convert(varchar(5),year(D_OEDate)),3,4)," & _
'"convert(varchar(2),substring(d_updateddate,9,10))+'/'+substring(datename(m,d_updateddate),1,3)+'/'+substring(convert(varchar(5),year(d_updateddate)),3,4),N_recordid,T_AreaCode,T_AreaName,T_BrOENo,T_Conv,T_CustCode,T_Custname,T_DeptCode,T_DeptName,T_ICNo,T_ICSNo,T_OENO,T_orgAreaCode,T_OriginatingAName,T_PMFrequency,t_pono,T_Remarks,T_resolution,T_response,T_SLARemarks,T_SLAType,T_sourceid,T_Status,T_supAreaCode,T_SupportingANAme,T_year from Tbl_installation where Tbl_installation.d_updateddate >= " & glblDateConnect & installation_header & glblDateConnect & " ")


Call doSqlInsert("INSERT INTO up...Tbl_installation_oldconfiguration(chdflg,f_backline,t_oemvendor,d_SPEDt,D_condate,D_WarrantyEndDate,D_WarrantyStDate,N_AMCValue,N_ICConfigNo,n_recordid,N_Saleprice,N_WarrantyPeriod,T_Address,t_amcoe,T_AreaCode,T_Cancel_Reason_Code,T_ConfigDetails,T_conflag,t_conver,T_DeliveredDt,T_DeptCode,T_Despatched,T_DespatchedAName,T_DespatchedDt,T_DollarFlag,T_Flag,T_HostId,T_InsFlag,T_InvNo,T_LocalPurchase,T_machinemodel,T_MachineNumber,T_OlsrFlag,T_OlsrRefNo,T_OriginatingAName,T_Remarks,t_servicepack,T_sourceid,T_SupportingANAme,T_WarrantyType,T_year,divi,t_conper,t_phno) " & _
"SELECT chdflg,f_backline,t_oemvendor,replace(convert(varchar(11),cast(d_SPEDt as datetime),113),' ','/'),convert(varchar(2),substring(D_condate,9,10))+'/'+substring(datename(m,D_condate),1,3)+'/'+substring(convert(varchar(5),year(D_condate)),3,4),convert(varchar(2),substring(D_WarrantyEndDate,9,10))+'/'+substring(datename(m,D_WarrantyEndDate),1,3)+'/'+substring(convert(varchar(5),year(D_WarrantyEndDate)),3,4)," & _
"convert(varchar(2),substring(D_WarrantyStDate,9,10))+'/'+substring(datename(m,D_WarrantyStDate),1,3)+'/'+substring(convert(varchar(5),year(D_WarrantyStDate)),3,4),N_AMCValue,N_ICConfigNo,n_recordid,N_Saleprice,N_WarrantyPeriod,T_Address,t_amcoe,T_AreaCode,T_Cancel_Reason_Code,T_ConfigDetails,T_conflag,t_conver,T_DeliveredDt,T_DeptCode,T_Despatched,T_DespatchedAName,convert(varchar(2),substring(t_despatcheddt,9,10))+'/'+substring(datename(m,t_despatcheddt),1,3)+'/'+substring(convert(varchar(5),year(t_despatcheddt)),3,4),T_DollarFlag,T_Flag,T_HostId,T_InsFlag,T_InvNo,T_LocalPurchase,T_machinemodel,T_MachineNumber,T_OlsrFlag,T_OlsrRefNo,T_OriginatingAName,T_Remarks,t_servicepack,T_sourceid,T_SupportingANAme,T_WarrantyType,T_year,divi,t_conper,t_phno from  Tbl_installation_oldconfiguration  where n_recordid in (select Tbl_installation.n_recordid from Tbl_installation where Tbl_installation.d_updateddate >= " & glblDateConnect & installation_header & glblDateConnect & ") ")

'Call doSqlInsert("INSERT INTO HOCSMSUP.HOCSMS.DBO.Tbl_installation_oldconfiguration(chdflg,f_backline,t_oemvendor,d_SPEDt,D_condate,D_WarrantyEndDate,D_WarrantyStDate,N_AMCValue,N_ICConfigNo,n_recordid,N_Saleprice,N_WarrantyPeriod,T_Address,t_amcoe,T_AreaCode,T_Cancel_Reason_Code,T_ConfigDetails,T_conflag,t_conver,T_DeliveredDt,T_DeptCode,T_Despatched,T_DespatchedAName,T_DespatchedDt,T_DollarFlag,T_Flag,T_HostId,T_InsFlag,T_InvNo,T_LocalPurchase,T_machinemodel,T_MachineNumber,T_OlsrFlag,T_OlsrRefNo,T_OriginatingAName,T_Remarks,t_servicepack,T_sourceid,T_SupportingANAme,T_WarrantyType,T_year,divi,t_conper,t_phno) " & _
'"SELECT chdflg,f_backline,t_oemvendor,replace(convert(varchar(11),cast(d_SPEDt as datetime),113),' ','/'),convert(varchar(2),substring(D_condate,9,10))+'/'+substring(datename(m,D_condate),1,3)+'/'+substring(convert(varchar(5),year(D_condate)),3,4),convert(varchar(2),substring(D_WarrantyEndDate,9,10))+'/'+substring(datename(m,D_WarrantyEndDate),1,3)+'/'+substring(convert(varchar(5),year(D_WarrantyEndDate)),3,4)," & _
'"convert(varchar(2),substring(D_WarrantyStDate,9,10))+'/'+substring(datename(m,D_WarrantyStDate),1,3)+'/'+substring(convert(varchar(5),year(D_WarrantyStDate)),3,4),N_AMCValue,N_ICConfigNo,n_recordid,N_Saleprice,N_WarrantyPeriod,T_Address,t_amcoe,T_AreaCode,T_Cancel_Reason_Code,T_ConfigDetails,T_conflag,t_conver,T_DeliveredDt,T_DeptCode,T_Despatched,T_DespatchedAName,convert(varchar(2),substring(t_despatcheddt,9,10))+'/'+substring(datename(m,t_despatcheddt),1,3)+'/'+substring(convert(varchar(5),year(t_despatcheddt)),3,4),T_DollarFlag,T_Flag,T_HostId,T_InsFlag,T_InvNo,T_LocalPurchase,T_machinemodel,T_MachineNumber,T_OlsrFlag,T_OlsrRefNo,T_OriginatingAName,T_Remarks,t_servicepack,T_sourceid,T_SupportingANAme,T_WarrantyType,T_year,divi,t_conper,t_phno from  Tbl_installation_oldconfiguration  where n_recordid in (select Tbl_installation.n_recordid from Tbl_installation where Tbl_installation.d_updateddate >= " & glblDateConnect & installation_header & glblDateConnect & ") ")



Call doSqlInsert("INSERT INTO up...Tbl_installation_sun(D_WarrantyEndDate,D_WarrantyStDate,N_ICConfigNo,n_recordid,N_srno,N_WarrantyPeriod,T_ServiceType,T_sourceid,t_sunreg,T_year) SELECT convert(varchar(2),substring(D_WarrantyEndDate,9,10))+'/'+substring(datename(m,D_WarrantyEndDate),1,3)+'/'+substring(convert(varchar(5),year(D_WarrantyEndDate)),3,4),convert(varchar(2),substring(D_WarrantyStDate,9,10))+'/'+substring(datename(m,D_WarrantyStDate),1,3)+'/'+substring(convert(varchar(5),year(D_WarrantyStDate)),3,4),N_ICConfigNo,n_recordid,N_srno,N_WarrantyPeriod,T_ServiceType,T_sourceid,t_sunreg,T_year from Tbl_installation_sun where n_recordid in (select Tbl_installation.n_recordid from Tbl_installation where Tbl_installation.d_updateddate >= " & glblDateConnect & installation_header & glblDateConnect & ")")

'Call doSqlInsert("INSERT INTO HOCSMSUP.HOCSMS.DBO.Tbl_installation_sun(D_WarrantyEndDate,D_WarrantyStDate,N_ICConfigNo,n_recordid,N_srno,N_WarrantyPeriod,T_ServiceType,T_sourceid,t_sunreg,T_year) SELECT convert(varchar(2),substring(D_WarrantyEndDate,9,10))+'/'+substring(datename(m,D_WarrantyEndDate),1,3)+'/'+substring(convert(varchar(5),year(D_WarrantyEndDate)),3,4),convert(varchar(2),substring(D_WarrantyStDate,9,10))+'/'+substring(datename(m,D_WarrantyStDate),1,3)+'/'+substring(convert(varchar(5),year(D_WarrantyStDate)),3,4),N_ICConfigNo,n_recordid,N_srno,N_WarrantyPeriod,T_ServiceType,T_sourceid,t_sunreg,T_year from Tbl_installation_sun where n_recordid in (select Tbl_installation.n_recordid from Tbl_installation where Tbl_installation.d_updateddate >= " & glblDateConnect & installation_header & glblDateConnect & ")")




'Call doSqlInsert("INSERT INTO Tbl_Installation_Failure IN '" + udtsourceInfo.strUploadPath + "'SELECT * FROM Tbl_Installation_Failure where Tbl_installation_failure.d_updateddate >= " & glblDateConnect & installation_failure_header & glblDateConnect & "")
't_practi_code

Call doSqlInsert("INSERT INTO up...Tbl_amc_Header(t_site_stock,T_AmcType,N_Basecontractvalue,n_b2bvalue,oldcont,t_hocerem,csd_yesno,t_Penalty,chdfull,D_AMCContractDate,D_AMCExpiryDate,D_AMCStartDate,D_updateddate,d_sysdate,n_recordid,N_AMCContractValue,N_AMCPeriod,N_BilledValue,gsdvalue,esdvalue,gsdpercent,esdpercent,N_BillAmount,T_deliverables,T_CustCode,T_AMCContractNumber,T_AreaCode,T_DeptCode,T_CustName,T_AreaName,T_DeptName,T_Conversiontype,T_AmcType,T_conflag,T_BillFlag,T_Spectrum,T_OriginatingAName,T_OriginatingAreaCode,T_sourceid,T_resolution,T_OlsrFlag,T_SLAType,T_Remarks,T_SLARemarks,T_response,T_BrNo,T_POReference,N_BillType,t_sun,T_year,T_Cancel_Reason_Code,T_PMFrequency,t_clari,t_oe,backno,bookby,ins,t_adnlscope,t_practi_code" & _
") SELECT t_site_stock,T_AmcType,N_Basecontractvalue,n_b2bvalue,oldcont,t_hocerem,csd_yesno,t_Penalty,chdfull,convert(varchar(2),substring(D_AMCContractDate,9,10))+'/'+substring(datename(m,D_AMCContractDate),1,3)+'/'+substring(convert(varchar(5),year(D_AMCContractDate)),3,4),convert(varchar(2),substring(D_AMCExpiryDate,9,10))+'/'+substring(datename(m,D_AMCExpiryDate),1,3)+'/'+substring(convert(varchar(5),year(D_AMCExpiryDate)),3,4),convert(varchar(2),substring(D_AMCStartDate,9,10))+'/'+substring(datename(m,D_AMCStartDate),1,3)+'/'+substring(convert(varchar(5),year(D_AMCStartDate)),3,4)," & _
"case when (d_updateddate is not null and  Ltrim(rtrim(d_updateddate)) <> '') then convert(varchar(2), substring(d_updateddate,9,10))+'/'+substring(datename(m,d_updateddate),1,3)+'/'+substring(convert(varchar(5),year(d_updateddate)),3,4) else '01/Jan/2014' end as d_updateddate ,convert(varchar(2),substring(d_sysdate,9,10))+'/'+substring(datename(m,d_sysdate),1,3)+'/'+substring(convert(varchar(5),year(d_sysdate)),3,4)," & _
"n_recordid,N_AMCContractValue,N_AMCPeriod,N_BilledValue,gsdvalue,esdvalue,gsdpercent,esdpercent,N_BillAmount,T_deliverables,T_CustCode,T_AMCContractNumber,T_AreaCode,T_DeptCode,T_CustName,T_AreaName,T_DeptName,T_Conversiontype,T_AmcType,T_conflag,T_BillFlag,T_Spectrum,T_OriginatingAName,T_OriginatingAreaCode,T_sourceid,T_resolution,T_OlsrFlag,T_SLAType,T_Remarks,T_SLARemarks,T_response,T_BrNo,T_POReference,N_BillType,t_sun,T_year,T_Cancel_Reason_Code,T_PMFrequency,t_clari,t_oe,backno,bookby,ins,t_adnlscope,t_practi_code FROM Tbl_amc_Header_ho where ((d_updateddate >= " & glblDateConnect & amc_header1 & glblDateConnect & ") or  ((d_updateddate is null or d_updateddate = '')  and D_AMCExpiryDate >= " & glblDateConnect & " convert(varchar(10),current_timestamp,126) " & glblDateConnect & "))")

'OLD
'Call doSqlInsert("INSERT INTO up...Tbl_amc_Header(t_site_stock,T_AmcType,N_Basecontractvalue,n_b2bvalue,oldcont,t_hocerem,csd_yesno,t_Penalty,chdfull,D_AMCContractDate,D_AMCExpiryDate,D_AMCStartDate,D_updateddate,d_sysdate,n_recordid,N_AMCContractValue,N_AMCPeriod,N_BilledValue,gsdvalue,esdvalue,gsdpercent,esdpercent,N_BillAmount,T_deliverables,T_CustCode,T_AMCContractNumber,T_AreaCode,T_DeptCode,T_CustName,T_AreaName,T_DeptName,T_Conversiontype,T_AmcType,T_conflag,T_BillFlag,T_Spectrum,T_OriginatingAName,T_OriginatingAreaCode,T_sourceid,T_resolution,T_OlsrFlag,T_SLAType,T_Remarks,T_SLARemarks,T_response,T_BrNo,T_POReference,N_BillType,t_sun,T_year,T_Cancel_Reason_Code,T_PMFrequency,t_clari,t_oe,backno,bookby,ins,t_adnlscope" & _
'") SELECT t_site_stock,T_AmcType,N_Basecontractvalue,n_b2bvalue,oldcont,t_hocerem,csd_yesno,t_Penalty,chdfull,convert(varchar(2),substring(D_AMCContractDate,9,10))+'/'+substring(datename(m,D_AMCContractDate),1,3)+'/'+substring(convert(varchar(5),year(D_AMCContractDate)),3,4),convert(varchar(2),substring(D_AMCExpiryDate,9,10))+'/'+substring(datename(m,D_AMCExpiryDate),1,3)+'/'+substring(convert(varchar(5),year(D_AMCExpiryDate)),3,4),convert(varchar(2),substring(D_AMCStartDate,9,10))+'/'+substring(datename(m,D_AMCStartDate),1,3)+'/'+substring(convert(varchar(5),year(D_AMCStartDate)),3,4)," & _
'"case when (d_updateddate is not null and  Ltrim(rtrim(d_updateddate)) <> '') then convert(varchar(2), substring(d_updateddate,9,10))+'/'+substring(datename(m,d_updateddate),1,3)+'/'+substring(convert(varchar(5),year(d_updateddate)),3,4) else '01/Jan/2014' end as d_updateddate ,convert(varchar(2),substring(d_sysdate,9,10))+'/'+substring(datename(m,d_sysdate),1,3)+'/'+substring(convert(varchar(5),year(d_sysdate)),3,4)," & _
'"n_recordid,N_AMCContractValue,N_AMCPeriod,N_BilledValue,gsdvalue,esdvalue,gsdpercent,esdpercent,N_BillAmount,T_deliverables,T_CustCode,T_AMCContractNumber,T_AreaCode,T_DeptCode,T_CustName,T_AreaName,T_DeptName,T_Conversiontype,T_AmcType,T_conflag,T_BillFlag,T_Spectrum,T_OriginatingAName,T_OriginatingAreaCode,T_sourceid,T_resolution,T_OlsrFlag,T_SLAType,T_Remarks,T_SLARemarks,T_response,T_BrNo,T_POReference,N_BillType,t_sun,T_year,T_Cancel_Reason_Code,T_PMFrequency,t_clari,t_oe,backno,bookby,ins,t_adnlscope FROM Tbl_amc_Header_ho where ((d_updateddate >= " & glblDateConnect & amc_header1 & glblDateConnect & ") or  ((d_updateddate is null or d_updateddate = '')  and D_AMCExpiryDate >= " & glblDateConnect & " convert(varchar(10),current_timestamp,126) " & glblDateConnect & "))")
'





'strsql = " SELECT oldcont,t_hocerem,csd_yesno,t_Penalty,chdfull,convert(varchar(2),substring(D_AMCContractDate,9,10))+'/'+substring(datename(m,D_AMCContractDate),1,3)+'/'+substring(convert(varchar(5),year(D_AMCContractDate)),3,4),convert(varchar(2),substring(D_AMCExpiryDate,9,10))+'/'+substring(datename(m,D_AMCExpiryDate),1,3)+'/'+substring(convert(varchar(5),year(D_AMCExpiryDate)),3,4),convert(varchar(2),substring(D_AMCStartDate,9,10))+'/'+substring(datename(m,D_AMCStartDate),1,3)+'/'+substring(convert(varchar(5),year(D_AMCStartDate)),3,4)," & _
"convert(varchar(2),substring(D_PODate,9,10))+'/'+substring(datename(m,D_PODate),1,3)+'/'+substring(convert(varchar(5),year(D_PODate)),3,4),convert(varchar(2),case when (d_updateddate is not null and  Ltrim(rtrim(d_updateddate)) <> '') then substring(d_updateddate,9,10))+'/'+substring(datename(m,d_updateddate),1,3)+'/'+substring(convert(varchar(5),year(d_updateddate)),3,4) else '01/Jan/2014' end as d_updateddate ,convert(varchar(2),substring(d_sysdate,9,10))+'/'+substring(datename(m,d_sysdate),1,3)+'/'+substring(convert(varchar(5),year(d_sysdate)),3,4)," & _
"n_recordid,N_AMCContractValue,N_AMCPeriod,N_BilledValue,gsdvalue,esdvalue,gsdpercent,esdpercent,N_BillAmount,T_deliverables,T_CustCode,T_AMCContractNumber,T_AreaCode,T_DeptCode,T_CustName,T_AreaName,T_DeptName,T_Conversiontype,T_AmcType,T_conflag,T_BillFlag,T_Spectrum,T_OriginatingAName,T_OriginatingAreaCode,T_sourceid,T_resolution,T_OlsrFlag,T_SLAType,T_Remarks,T_SLARemarks,T_response,T_BrNo,T_POReference,N_BillType,t_sun,T_year,T_Cancel_Reason_Code,T_PMFrequency,t_clari,t_oe,backno,bookby,ins,t_adnlscope FROM Tbl_amc_Header_ho where ((d_updateddate >= " & glblDateConnect & amc_header1 & glblDateConnect & ") or  ((d_updateddate is null or d_updateddate = '')  and D_AMCExpiryDate >= " & glblDateConnect & " convert(varchar(10),current_timestamp,126) " & glblDateConnect & "))"
'strsql = "SELECT oldcont,t_hocerem,csd_yesno,t_Penalty,chdfull,convert(varchar(2),substring(D_AMCContractDate,9,10))+'/'+substring(datename(m,D_AMCContractDate),1,3)+'/'+substring(convert(varchar(5),year(D_AMCContractDate)),3,4),convert(varchar(2),substring(D_AMCExpiryDate,9,10))+'/'+substring(datename(m,D_AMCExpiryDate),1,3)+'/'+substring(convert(varchar(5),year(D_AMCExpiryDate)),3,4),convert(varchar(2),substring(D_AMCStartDate,9,10))+'/'+substring(datename(m,D_AMCStartDate),1,3)+'/'+substring(convert(varchar(5),year(D_AMCStartDate)),3,4)," &
'"convert(varchar(2),substring(D_PODate,9,10))+'/'+substring(datename(m,D_PODate),1,3)+'/'+substring(convert(varchar(5),year(D_PODate)),3,4),convert(varchar(2),substring(d_updateddate,9,10))+'/'+substring(datename(m,d_updateddate),1,3)+'/'+substring(convert(varchar(5),year(d_updateddate)),3,4),convert(varchar(2),substring(d_sysdate,9,10))+'/'+substring(datename(m,d_sysdate),1,3)+'/'+substring(convert(varchar(5),year(d_sysdate)),3,4)," & _
'"n_recordid,N_AMCContractValue,N_AMCPeriod,N_BilledValue,gsdvalue,esdvalue,gsdpercent,esdpercent,N_BillAmount,T_deliverables,T_CustCode,T_AMCContractNumber,T_AreaCode,T_DeptCode,T_CustName,T_AreaName,T_DeptName,T_Conversiontype,T_AmcType,T_conflag,T_BillFlag,T_Spectrum,T_OriginatingAName,T_OriginatingAreaCode,T_sourceid,T_resolution,T_OlsrFlag,T_SLAType,T_Remarks,T_SLARemarks,T_response,T_BrNo,T_POReference,N_BillType,t_sun,T_year,T_Cancel_Reason_Code,T_PMFrequency,t_clari,t_oe,backno,bookby,ins,t_adnlscope FROM Tbl_amc_Header_ho where ((d_updateddate >= " & glblDateConnect & amc_header1 & glblDateConnect & ") or  ((d_updateddate is null or d_updateddate = '')  and D_AMCExpiryDate >= " & glblDateConnect & " convert(varchar(10),current_timestamp,126) " & glblDateConnect & "))"

 'strsql = "SELECT oldcont,t_hocerem,csd_yesno,t_Penalty,chdfull,convert(varchar(2),substring(D_AMCContractDate,9,10))+'/'+substring(datename(m,D_AMCContractDate),1,3)+'/'+substring(convert(varchar(5),year(D_AMCContractDate)),3,4),convert(varchar(2),substring(D_AMCExpiryDate,9,10))+'/'+substring(datename(m,D_AMCExpiryDate),1,3)+'/'+substring(convert(varchar(5),year(D_AMCExpiryDate)),3,4),convert(varchar(2),substring(D_AMCStartDate,9,10))+'/'+substring(datename(m,D_AMCStartDate),1,3)+'/'+substring(convert(varchar(5),year(D_AMCStartDate)),3,4)," &
'"convert(varchar(2),substring(D_PODate,9,10))+'/'+substring(datename(m,D_PODate),1,3)+'/'+substring(convert(varchar(5),year(D_PODate)),3,4),convert(varchar(2),substring(d_updateddate,9,10))+'/'+substring(datename(m,d_updateddate),1,3)+'/'+substring(convert(varchar(5),year(d_updateddate)),3,4),convert(varchar(2),substring(d_sysdate,9,10))+'/'+substring(datename(m,d_sysdate),1,3)+'/'+substring(convert(varchar(5),year(d_sysdate)),3,4)," & _
'"n_recordid,N_AMCContractValue,N_AMCPeriod,N_BilledValue,gsdvalue,esdvalue,gsdpercent,esdpercent,N_BillAmount,T_deliverables,T_CustCode,T_AMCContractNumber,T_AreaCode,T_DeptCode,T_CustName,T_AreaName,T_DeptName,T_Conversiontype,T_AmcType,T_conflag,T_BillFlag,T_Spectrum,T_OriginatingAName,T_OriginatingAreaCode,T_sourceid,T_resolution,T_OlsrFlag,T_SLAType,T_Remarks,T_SLARemarks,T_response,T_BrNo,T_POReference,N_BillType,t_sun,T_year,T_Cancel_Reason_Code,T_PMFrequency,t_clari,t_oe,backno,bookby,ins,t_adnlscope FROM Tbl_amc_Header_ho where ((d_updateddate >= " & glblDateConnect & amc_header1 & glblDateConnect & ") or  ((d_updateddate is null or d_updateddate = '')  and D_AMCExpiryDate >= & glblDateConnect & " & "convert(varchar(10),current_timestamp,126)" & " & glblDateConnect &))"""
'Call doSqlInsert("INSERT INTO HOCSMSUP.HOCSMS.DBO.Tbl_amc_Header(csd_yesno,t_Penalty,chdfull,D_AMCContractDate,D_AMCExpiryDate,D_AMCStartDate,D_PODate,D_updateddate,d_sysdate,n_recordid,N_AMCContractValue,N_AMCPeriod,N_BilledValue,gsdvalue,esdvalue,gsdpercent,esdpercent,N_BillAmount,T_deliverables,T_CustCode,T_AMCContractNumber,T_AreaCode,T_DeptCode,T_CustName,T_AreaName,T_DeptName,T_Conversiontype,T_AmcType,T_conflag,T_BillFlag,T_Spectrum,T_OriginatingAName,T_OriginatingAreaCode,T_sourceid,T_resolution,T_OlsrFlag,T_SLAType,T_Remarks,T_SLARemarks,T_response,T_BrNo,T_POReference,N_BillType,t_sun,T_year,T_Cancel_Reason_Code,T_PMFrequency,t_clari,t_oe,backno,bookby,ins,t_adnlscope" & _
'") SELECT csd_yesno,t_Penalty,chdfull,convert(varchar(2),substring(D_AMCContractDate,9,10))+'/'+substring(datename(m,D_AMCContractDate),1,3)+'/'+substring(convert(varchar(5),year(D_AMCContractDate)),3,4),convert(varchar(2),substring(D_AMCExpiryDate,9,10))+'/'+substring(datename(m,D_AMCExpiryDate),1,3)+'/'+substring(convert(varchar(5),year(D_AMCExpiryDate)),3,4),convert(varchar(2),substring(D_AMCStartDate,9,10))+'/'+substring(datename(m,D_AMCStartDate),1,3)+'/'+substring(convert(varchar(5),year(D_AMCStartDate)),3,4)," & _
'"convert(varchar(2),substring(D_PODate,9,10))+'/'+substring(datename(m,D_PODate),1,3)+'/'+substring(convert(varchar(5),year(D_PODate)),3,4),convert(varchar(2),substring(d_updateddate,9,10))+'/'+substring(datename(m,d_updateddate),1,3)+'/'+substring(convert(varchar(5),year(d_updateddate)),3,4),convert(varchar(2),substring(d_sysdate,9,10))+'/'+substring(datename(m,d_sysdate),1,3)+'/'+substring(convert(varchar(5),year(d_sysdate)),3,4)," & _
'"n_recordid,N_AMCContractValue,N_AMCPeriod,N_BilledValue,gsdvalue,esdvalue,gsdpercent,esdpercent,N_BillAmount,T_deliverables,T_CustCode,T_AMCContractNumber,T_AreaCode,T_DeptCode,T_CustName,T_AreaName,T_DeptName,T_Conversiontype,T_AmcType,T_conflag,T_BillFlag,T_Spectrum,T_OriginatingAName,T_OriginatingAreaCode,T_sourceid,T_resolution,T_OlsrFlag,T_SLAType,T_Remarks,T_SLARemarks,T_response,T_BrNo,T_POReference,N_BillType,t_sun,T_year,T_Cancel_Reason_Code,T_PMFrequency,t_clari,t_oe,backno,bookby,ins,t_adnlscope FROM Tbl_amc_Header_ho where d_updateddate >= " & glblDateConnect & amc_header1 & glblDateConnect & " ")



Call doSqlInsert("INSERT INTO up...Tbl_amc_Detail(chdflg,t_resl,t_resp,t_slatype,d_enddate,f_backline,t_oem_vendor,t_oem_refno,t_oem_helpline,D_Condate,d_amcstartdate,d_amcexpirydate,N_AmcConfigSNo,n_recordid,N_Conversionrecordid,N_ConfigSno,N_NoEngineer,N_AMCValue,T_ConversionReason,divi,T_Cancel_Reason_Code,T_SiteName,T_BillLocation,T_BillLocationCode,T_Skillset,T_Hostid,T_sourceid,T_year,T_Conversiontype,T_Olsr,T_Olsrsequencenumber,T_OriginatingAName,T_OriginatingAreaCode,T_Contracttype,T_MachineModel,T_Machinenumber,T_Configuration,T_SupportingAName,T_SupportingAreaCode,T_CustAddr,T_AreaCode,T_DeptCode,T_RenewalFlag,T_OlsrFlag,T_conflag) SELECT" & _
" chdflg,t_resl,t_resp,t_slatype,replace(convert(varchar(11),cast(d_enddate as datetime),113),' ','/'),f_backline,t_oem_vendor,t_oem_refno,t_oem_helpline,convert(varchar(2),substring(D_Condate,9,10))+'/'+substring(datename(m,D_Condate),1,3)+'/'+substring(convert(varchar(5),year(D_Condate)),3,4),convert(varchar(2),substring(D_amcstartdate,9,10))+'/'+substring(datename(m,D_amcstartdate),1,3)+'/'+substring(convert(varchar(5),year(D_amcstartdate)),3,4),convert(varchar(2),substring(d_amcexpirydate,9,10))+'/'+substring(datename(m,d_amcexpirydate),1,3)+'/'+substring(convert(varchar(5),year(d_amcexpirydate)),3,4)," & _
"N_AmcConfigSNo,n_recordid,N_Conversionrecordid,N_ConfigSno,N_NoEngineer,N_AMCValue,T_ConversionReason,divi,T_Cancel_Reason_Code,T_SiteName,T_BillLocation,T_BillLocationCode,T_Skillset,T_Hostid,T_sourceid,T_year,T_Conversiontype,T_Olsr,T_Olsrsequencenumber,T_OriginatingAName,T_OriginatingAreaCode,T_Contracttype,T_MachineModel,T_Machinenumber,T_Configuration,T_SupportingAName,T_SupportingAreaCode,T_CustAddr,T_AreaCode,T_DeptCode,T_RenewalFlag,T_OlsrFlag,T_conflag FROM Tbl_amc_Detail_ho where n_recordid in(select Tbl_amc_Header_ho.n_recordid from Tbl_amc_Header_ho where Tbl_amc_Header_ho.d_updateddate >= " & glblDateConnect & amc_header1 & glblDateConnect & ")")


'Call doSqlInsert("INSERT INTO HOCSMSUP.HOCSMS.DBO.Tbl_amc_Detail(chdflg,t_resl,t_resp,t_slatype,d_enddate,f_backline,t_oem_vendor,t_oem_refno,t_oem_helpline,D_Condate,d_amcstartdate,d_amcexpirydate,N_AmcConfigSNo,n_recordid,N_Conversionrecordid,N_ConfigSno,N_NoEngineer,N_AMCValue,T_ConversionReason,divi,T_Cancel_Reason_Code,T_SiteName,T_BillLocation,T_BillLocationCode,T_Skillset,T_Hostid,T_sourceid,T_year,T_Conversiontype,T_Olsr,T_Olsrsequencenumber,T_OriginatingAName,T_OriginatingAreaCode,T_Contracttype,T_MachineModel,T_Machinenumber,T_Configuration,T_SupportingAName,T_SupportingAreaCode,T_CustAddr,T_AreaCode,T_DeptCode,T_RenewalFlag,T_OlsrFlag,T_conflag) SELECT" & _
" chdflg,t_resl,t_resp,t_slatype,replace(convert(varchar(11),cast(d_enddate as datetime),113),' ','/'),f_backline,t_oem_vendor,t_oem_refno,t_oem_helpline,convert(varchar(2),substring(D_Condate,9,10))+'/'+substring(datename(m,D_Condate),1,3)+'/'+substring(convert(varchar(5),year(D_Condate)),3,4),convert(varchar(2),substring(D_amcstartdate,9,10))+'/'+substring(datename(m,D_amcstartdate),1,3)+'/'+substring(convert(varchar(5),year(D_amcstartdate)),3,4),convert(varchar(2),substring(d_amcexpirydate,9,10))+'/'+substring(datename(m,d_amcexpirydate),1,3)+'/'+substring(convert(varchar(5),year(d_amcexpirydate)),3,4)," & _
"N_AmcConfigSNo,n_recordid,N_Conversionrecordid,N_ConfigSno,N_NoEngineer,N_AMCValue,T_ConversionReason,divi,T_Cancel_Reason_Code,T_SiteName,T_BillLocation,T_BillLocationCode,T_Skillset,T_Hostid,T_sourceid,T_year,T_Conversiontype,T_Olsr,T_Olsrsequencenumber,T_OriginatingAName,T_OriginatingAreaCode,T_Contracttype,T_MachineModel,T_Machinenumber,T_Configuration,T_SupportingAName,T_SupportingAreaCode,T_CustAddr,T_AreaCode,T_DeptCode,T_RenewalFlag,T_OlsrFlag,T_conflag FROM Tbl_amc_Detail_ho where n_recordid in(select Tbl_amc_Header_ho.n_recordid from Tbl_amc_Header_ho where Tbl_amc_Header_ho.d_updateddate >= " & glblDateConnect & amc_header1 & glblDateConnect & ")")



adcnDb.Execute "delete from up...tbl_amc_detail where n_recordid in(select n_recordid from tbl_amc_header_ho where t_amccontractnumber in(select contno from tbl_amc_do_not_upload))"

'adcnDb.Execute "delete from HOCSMSUP.HOCSMS.DBO.tbl_amc_detail where n_recordid in(select n_recordid from tbl_amc_header_ho where t_amccontractnumber in(select contno from tbl_amc_do_not_upload))"

adcnDb.Execute "delete from up...tbl_amc_header where t_amccontractnumber in(select contno from tbl_amc_do_not_upload)"

'adcnDb.Execute "delete from HOCSMSUP.HOCSMS.DBO.tbl_amc_header where t_amccontractnumber in(select contno from tbl_amc_do_not_upload)"

'Call doSqlInsert("INSERT INTO up...Tbl_AMC_Billing(D_DueDate,D_From,D_To,N_Amount,N_BillingNo,n_recordid,T_BillLocCode,T_BillLocName,T_sourceid,t_uniqueno,T_year) SELECT convert(varchar(2),substring(D_DueDate,9,10))+'/'+substring(datename(m,D_DueDate),1,3)+'/'+substring(convert(varchar(5),year(D_DueDate)),3,4),convert(varchar(2),substring(D_From,9,10))+'/'+substring(datename(m,D_From),1,3)+'/'+substring(convert(varchar(5),year(D_From)),3,4),convert(varchar(2),substring(D_To,9,10))+'/'+substring(datename(m,D_To),1,3)+'/'+substring(convert(varchar(5),year(D_To)),3,4),N_Amount,N_BillingNo,n_recordid,T_BillLocCode,T_BillLocName,T_sourceid,t_uniqueno,T_year FROM Tbl_AMC_Billing_ho where n_recordid in (select Tbl_amc_Header_ho.n_recordid from Tbl_amc_Header_ho where Tbl_amc_Header_ho.d_updateddate >= " & glblDateConnect & amc_header1 & glblDateConnect & ")")
Call doSqlInsert("INSERT INTO up...Tbl_amc_sun(D_AMCExpiryDate,D_AMCStartDate,N_AmcConfigSNo,N_AMCPeriod,n_recordid,N_srno,T_ServiceType,T_sourceid,T_year) SELECT convert(varchar(2),substring(D_AMCExpiryDate,9,10))+'/'+substring(datename(m,D_AMCExpiryDate),1,3)+'/'+substring(convert(varchar(5),year(D_AMCExpiryDate)),3,4),convert(varchar(2),substring(D_AMCStartDate,9,10))+'/'+substring(datename(m,D_AMCStartDate),1,3)+'/'+substring(convert(varchar(5),year(D_AMCStartDate)),3,4),N_AmcConfigSNo,N_AMCPeriod,n_recordid,N_srno,T_ServiceType,T_sourceid,T_year FROM Tbl_amc_sun where n_recordid in(select Tbl_amc_Header_ho.n_recordid from Tbl_amc_Header_ho where Tbl_amc_Header_ho.d_updateddate >= " & glblDateConnect & amc_header1 & glblDateConnect & ")")


'Call doSqlInsert("INSERT INTO HOCSMSUP.HOCSMS.DBO.Tbl_amc_sun(D_AMCExpiryDate,D_AMCStartDate,N_AmcConfigSNo,N_AMCPeriod,n_recordid,N_srno,T_ServiceType,T_sourceid,T_year) SELECT convert(varchar(2),substring(D_AMCExpiryDate,9,10))+'/'+substring(datename(m,D_AMCExpiryDate),1,3)+'/'+substring(convert(varchar(5),year(D_AMCExpiryDate)),3,4),convert(varchar(2),substring(D_AMCStartDate,9,10))+'/'+substring(datename(m,D_AMCStartDate),1,3)+'/'+substring(convert(varchar(5),year(D_AMCStartDate)),3,4),N_AmcConfigSNo,N_AMCPeriod,n_recordid,N_srno,T_ServiceType,T_sourceid,T_year FROM Tbl_amc_sun where n_recordid in(select Tbl_amc_Header_ho.n_recordid from Tbl_amc_Header_ho where Tbl_amc_Header_ho.d_updateddate >= " & glblDateConnect & amc_header1 & glblDateConnect & ")")

'Call doSqlInsert("insert into up...tbl_Amc_LocBill(N_BillAmt,n_recordid,n_srno,T_BillLocation,T_BillLocationCode,T_Location,T_LocCode,T_sourceid,T_year) select N_BillAmt,n_recordid,n_srno,T_BillLocation,T_BillLocationCode,T_Location,T_LocCode,T_sourceid,T_year from tbl_Amc_LocBill_ho where n_recordid in (select tbl_amc_header_ho.n_recordid from tbl_amc_header_ho where tbl_amc_header_ho.d_updateddate >= " & glblDateConnect & amc_header1 & glblDateConnect & ")")
'Call doSqlInsert("INSERT INTO Pra_header  IN '" + udtsourceInfo.strUploadPath + "' SELECT  * from Pra_header where Pra_header.d_updateddate >= " & glblDateConnect & Pra_header1 & glblDateConnect & "")
'Call doSqlInsert("INSERT INTO Pra_details IN '" + udtsourceInfo.strUploadPath + "'SELECT * from  Pra_details  where n_recordid in(select pra_header.n_recordid from Pra_header where pra_header.d_updateddate >= " & glblDateConnect & Pra_header1 & glblDateConnect & ") ")
'Call doSqlInsert("INSERT INTO pra_Billing IN '" + udtsourceInfo.strUploadPath + "'SELECT * FROM pra_Billing where n_recordid in(select Tbl_amc_Header.n_recordid from Tbl_amc_Header where Tbl_amc_Header.d_updateddate >= " & glblDateConnect & amc_header1 & glblDateConnect & ")")
'Call doSqlInsert("INSERT INTO Tbl_Callheader IN '" + udtsourceInfo.strUploadPath + "'SELECT * FROM Tbl_Callheader where d_updateddate >= " & glblDateConnect & CallRegistration1 & glblDateConnect & "")
'Call doSqlInsert("INSERT INTO Tbl_Calldetails IN '" + udtsourceInfo.strUploadPath + "'SELECT * from  Tbl_Calldetails where headerrec_id in(select n_recordid from  Tbl_Callheader where d_updateddate >= " & glblDateConnect & CallRegistration1 & glblDateConnect & ") ")

Call doSqlInsert("INSERT INTO up...transferdetails_calculated_by_areas(source_id,area,Cancel,certification,customer,engcertification,engineer,engskillset,instheader,p_make,p_model,p_type,pmfreq,Problem,sector,segment,servicetype,skillset,state,custeng) SELECT source_id,convert(varchar(2),substring(area,9,10))+'/'+substring(datename(m,area),1,3)+'/'+substring(convert(varchar(5),year(area)),3,4),convert(varchar(2),substring(Cancel,9,10))+'/'+substring(datename(m,Cancel),1,3)+'/'+substring(convert(varchar(5),year(Cancel)),3,4),convert(varchar(2),substring(certification,9,10))+'/'+substring(datename(m,certification),1,3)+'/'+substring(convert(varchar(5),year(certification)),3,4),convert(varchar(2),substring(customer,9,10))+'/'+substring(datename(m,customer),1,3)+'/'+substring(convert(varchar(5),year(customer)),3,4),convert(varchar(2),substring(engcertification,9,10))+'/'+substring(datename(m,engcertification),1,3)+'/'+substring(convert(varchar(5),year(engcertification)),3,4)," & _
"convert(varchar(2),substring(engineer,9,10))+'/'+substring(datename(m,engineer),1,3)+'/'+substring(convert(varchar(5),year(engineer)),3,4),convert(varchar(2),substring(engskillset,9,10))+'/'+substring(datename(m,engskillset),1,3)+'/'+substring(convert(varchar(5),year(engskillset)),3,4),convert(varchar(2),substring(instheader,9,10))+'/'+substring(datename(m,instheader),1,3)+'/'+substring(convert(varchar(5),year(instheader)),3,4),convert(varchar(2),substring(p_make,9,10))+'/'+substring(datename(m,p_make),1,3)+'/'+substring(convert(varchar(5),year(p_make)),3,4),convert(varchar(2),substring(p_model,9,10))+'/'+substring(datename(m,p_model),1,3)+'/'+substring(convert(varchar(5),year(p_model)),3,4),convert(varchar(2),substring(p_type,9,10))+'/'+substring(datename(m,p_type),1,3)+'/'+substring(convert(varchar(5),year(p_type)),3,4),convert(varchar(2),substring(pmfreq,9,10))+'/'+substring(datename(m,pmfreq),1,3)+'/'+substring(convert(varchar(5),year(pmfreq)),3,4)," & _
"convert(varchar(2),substring(Problem,9,10))+'/'+substring(datename(m,Problem),1,3)+'/'+substring(convert(varchar(5),year(Problem)),3,4),convert(varchar(2),substring(sector,9,10))+'/'+substring(datename(m,sector),1,3)+'/'+substring(convert(varchar(5),year(sector)),3,4),convert(varchar(2),substring(segment,9,10))+'/'+substring(datename(m,segment),1,3)+'/'+substring(convert(varchar(5),year(segment)),3,4),convert(varchar(2),substring(servicetype,9,10))+'/'+substring(datename(m,servicetype),1,3)+'/'+substring(convert(varchar(5),year(servicetype)),3,4),convert(varchar(2),substring(skillset,9,10))+'/'+substring(datename(m,skillset),1,3)+'/'+substring(convert(varchar(5),year(skillset)),3,4),convert(varchar(2),substring(state,9,10))+'/'+substring(datename(m,state),1,3)+'/'+substring(convert(varchar(5),year(state)),3,4),convert(varchar(2),substring(custeng,9,10))+'/'+substring(datename(m,custeng),1,3)+'/'+substring(convert(varchar(5),year(custeng)),3,4) FROM transferdetails_calculated_by_areas")

'Call doSqlInsert("INSERT INTO HOCSMSUP.HOCSMS.DBO.transferdetails_calculated_by_areas(source_id,area,Cancel,certification,customer,engcertification,engineer,engskillset,instheader,p_make,p_model,p_type,pmfreq,Problem,sector,segment,servicetype,skillset,state,custeng) SELECT source_id,convert(varchar(2),substring(area,9,10))+'/'+substring(datename(m,area),1,3)+'/'+substring(convert(varchar(5),year(area)),3,4),convert(varchar(2),substring(Cancel,9,10))+'/'+substring(datename(m,Cancel),1,3)+'/'+substring(convert(varchar(5),year(Cancel)),3,4),convert(varchar(2),substring(certification,9,10))+'/'+substring(datename(m,certification),1,3)+'/'+substring(convert(varchar(5),year(certification)),3,4),convert(varchar(2),substring(customer,9,10))+'/'+substring(datename(m,customer),1,3)+'/'+substring(convert(varchar(5),year(customer)),3,4),convert(varchar(2),substring(engcertification,9,10))+'/'+substring(datename(m,engcertification),1,3)+'/'+substring(convert(varchar(5),year(engcertification)),3,4)," & _
'"convert(varchar(2),substring(engineer,9,10))+'/'+substring(datename(m,engineer),1,3)+'/'+substring(convert(varchar(5),year(engineer)),3,4),convert(varchar(2),substring(engskillset,9,10))+'/'+substring(datename(m,engskillset),1,3)+'/'+substring(convert(varchar(5),year(engskillset)),3,4),convert(varchar(2),substring(instheader,9,10))+'/'+substring(datename(m,instheader),1,3)+'/'+substring(convert(varchar(5),year(instheader)),3,4),convert(varchar(2),substring(p_make,9,10))+'/'+substring(datename(m,p_make),1,3)+'/'+substring(convert(varchar(5),year(p_make)),3,4),convert(varchar(2),substring(p_model,9,10))+'/'+substring(datename(m,p_model),1,3)+'/'+substring(convert(varchar(5),year(p_model)),3,4),convert(varchar(2),substring(p_type,9,10))+'/'+substring(datename(m,p_type),1,3)+'/'+substring(convert(varchar(5),year(p_type)),3,4),convert(varchar(2),substring(pmfreq,9,10))+'/'+substring(datename(m,pmfreq),1,3)+'/'+substring(convert(varchar(5),year(pmfreq)),3,4)," & _
'"convert(varchar(2),substring(Problem,9,10))+'/'+substring(datename(m,Problem),1,3)+'/'+substring(convert(varchar(5),year(Problem)),3,4),convert(varchar(2),substring(sector,9,10))+'/'+substring(datename(m,sector),1,3)+'/'+substring(convert(varchar(5),year(sector)),3,4),convert(varchar(2),substring(segment,9,10))+'/'+substring(datename(m,segment),1,3)+'/'+substring(convert(varchar(5),year(segment)),3,4),convert(varchar(2),substring(servicetype,9,10))+'/'+substring(datename(m,servicetype),1,3)+'/'+substring(convert(varchar(5),year(servicetype)),3,4),convert(varchar(2),substring(skillset,9,10))+'/'+substring(datename(m,skillset),1,3)+'/'+substring(convert(varchar(5),year(skillset)),3,4),convert(varchar(2),substring(state,9,10))+'/'+substring(datename(m,state),1,3)+'/'+substring(convert(varchar(5),year(state)),3,4),convert(varchar(2),substring(custeng,9,10))+'/'+substring(datename(m,custeng),1,3)+'/'+substring(convert(varchar(5),year(custeng)),3,4) FROM transferdetails_calculated_by_areas")


'Call doSqlInsert("insert into tbl_del_log_file IN '" & udtsourceInfo.strUploadPath & "' select * from tbl_del_log_file where DEL_DATE >= " & glblDateConnect & ProcessDate & glblDateConnect & "")
Call doSqlInsert("insert into up...tbl_source(T_SourceID, t_exe_version,t_Database_version) select T_SourceID, t_exe_version,t_Database_version from Tbl_Source")

'Call doSqlInsert("insert into HOCSMSUP.HOCSMS.DBO.tbl_source(T_SourceID, t_exe_version,t_Database_version) select T_SourceID, t_exe_version,t_Database_version from Tbl_Source")

'db1.Close
'db.Close
ProgressBar.Value = ProgressBar.Value + 20
Me.Refresh
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdprocess_Click()
Dim adrssource As New ADODB.Recordset
shsignal.Visible = False
Label3.Visible = False
Dim SourceFile, DestinationFile
Dim localvar As String
Label1.Visible = False
localvar = MsgBox("Administrator Should Ensure That No Other  Service Is Performed In The CSMS Package During The DATA TRANSFER. " & vbCrLf & _
                    vbCrLf & "NOTE:  " & vbCrLf & _
                    "*     DATA TRANSFER Should Be Run Only In The CSMS Server" & _
                    vbCrLf & vbCrLf & "*     Ensure That Download Is Performed Before DATA TRANSFER    " & _
                    vbCrLf & vbCrLf & "Do You Want To Run The Process", vbYesNo + vbExclamation, "STOP OTHER SERVICES IN CSMS BEFORE PERFORMING DATA TRANSFER ")

If localvar = vbYes Then
    shsignal.Visible = True
    Label3.Visible = True
    shsignal.FillColor = RGB(0, 256, 0)
    Label1.Visible = True
    Label1.Refresh
    cmdProcess.Enabled = False
    'Db.Open "dsn=amctype", "", ""
    Call doSqlSelect("select t_uploadpath,t_backup_trans_path from Tbl_source", adrssource)
    SourceFile = adrssource("t_backup_trans_path")
    DestinationFile = adrssource("t_uploadpath")
    FileCopy SourceFile, DestinationFile
    ProgressBar.Value = ProgressBar.Value + 10
    'query
    opentransmdb
    records
    Me.Refresh
    ProgressBar.Refresh
    ProgressBar.Value = ProgressBar.Max
    MsgBox "Process Completed"
    Unload frmprocessb4upload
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

Private Function query()
Me.Refresh
ProgressBar.Refresh
Dim adrsa1 As New ADODB.Recordset
Dim adrsa2 As New ADODB.Recordset
Dim adrsa3 As New ADODB.Recordset
Dim adrsa4 As New ADODB.Recordset
Dim adrsa5 As New ADODB.Recordset
Dim adrsa6 As New ADODB.Recordset
Dim adrsa7 As New ADODB.Recordset
Dim adrsa8 As New ADODB.Recordset
Dim adrsa9 As New ADODB.Recordset
Dim adrsa10 As New ADODB.Recordset
Dim adrsa11 As New ADODB.Recordset
Dim adrsa12 As New ADODB.Recordset
Dim adrsa13 As New ADODB.Recordset
Dim adrsa14 As New ADODB.Recordset
Dim adrsa15 As New ADODB.Recordset
Dim adrsa16 As New ADODB.Recordset
Dim adrsa17 As New ADODB.Recordset
Dim adrsa18 As New ADODB.Recordset
Dim adrsa19 As New ADODB.Recordset
Dim adrsa20 As New ADODB.Recordset
Dim adrsa21 As New ADODB.Recordset
Dim adrsa22 As New ADODB.Recordset
Dim adrsa23 As New ADODB.Recordset
Dim adrsa24 As New ADODB.Recordset
Dim adrsa25 As New ADODB.Recordset
Dim adrsb1 As New ADODB.Recordset
Dim adrsb2 As New ADODB.Recordset
Dim adrsb3 As New ADODB.Recordset
Dim adrsb4 As New ADODB.Recordset
Dim adrsb5 As New ADODB.Recordset
Dim adrsb6 As New ADODB.Recordset
Dim adrsb7 As New ADODB.Recordset
Dim adrsb8 As New ADODB.Recordset
Dim adrsb9 As New ADODB.Recordset
Dim adrsb10 As New ADODB.Recordset
Dim adrsb11 As New ADODB.Recordset
Dim adrsb12 As New ADODB.Recordset
Dim adrsb13 As New ADODB.Recordset
Dim adrsb14 As New ADODB.Recordset
Dim adrsb15 As New ADODB.Recordset
Dim adrsb16 As New ADODB.Recordset
Dim adrsb17 As New ADODB.Recordset
Dim adrsb18 As New ADODB.Recordset
Dim adrsb19 As New ADODB.Recordset
Dim adrsb20 As New ADODB.Recordset
Dim adrsb21 As New ADODB.Recordset
Dim adrsb22 As New ADODB.Recordset
Dim adrsb23 As New ADODB.Recordset
Dim adrsb24 As New ADODB.Recordset
Dim adrsb25 As New ADODB.Recordset
Dim adrstransdet As New ADODB.Recordset
Dim straa As String
Dim strbb As String
'db.Open "dsn=amctype", "", ""
Call doSqlSelect("select max(N_RecordID) from ho_customer", adrsa1)
Call doSqlSelect("select count(N_RecordID) from ho_customer", adrsb1)
Call doSqlSelect("select max(Rec_ID) from sector_table", adrsa2)
Call doSqlSelect("select count(Rec_ID) from sector_table", adrsb2)
Call doSqlSelect("select max(Rec_ID) from segment_table", adrsa3)
Call doSqlSelect("select count(Rec_ID) from segment_table", adrsb3)
Call doSqlSelect("select max(N_RecordID) from tbl_country", adrsa4)
Call doSqlSelect("select count(N_RecordID) from tbl_country", adrsb4)
Call doSqlSelect("select max(N_RecordID) from tbl_machine_model", adrsa5)
Call doSqlSelect("select count(N_RecordID) from tbl_machine_model", adrsb5)
Call doSqlSelect("select max(N_RecordID) from tbl_machine_type", adrsa6)
Call doSqlSelect("select count(N_RecordID) from tbl_machine_type", adrsb6)
Call doSqlSelect("select max(N_RecordID) from tbl_region", adrsb6)
Call doSqlSelect("select count(N_RecordID) from tbl_region", adrsb7)
Call doSqlSelect("select max(N_RecordID) from tbl_state", adrsa8)
Call doSqlSelect("select count(N_RecordID) from tbl_state", adrsb8)
Call doSqlSelect("select max(N_RecordID) from tbl_vendor", adrsa9)
Call doSqlSelect("select count(N_RecordID) from tbl_vendor", adrsb9)
'-----------
Call doSqlSelect("select max(N_RecordID) from tbl_amc_billing", adrsa10)
Call doSqlSelect("select count(N_RecordID) from tbl_amc_billing", adrsb10)
Call doSqlSelect("select max(N_RecordID) from tbl_amc_config", adrsa11)
Call doSqlSelect("select count(N_RecordID) from tbl_amc_config", adrsb11)
Call doSqlSelect("select max(N_RecordID) from tbl_amc_contract_details", adrsa12)
Call doSqlSelect("select count(N_RecordID) from tbl_amc_contract_details", adrsb12)
Call doSqlSelect("select max(N_RecordID) from tbl_amc_location", adrsa13)
Call doSqlSelect("select count(N_RecordID) from tbl_amc_location", adrsb13)
Call doSqlSelect("select max(N_RecordID) from tbl_amc_machine_number", adrsa14)
Call doSqlSelect("select count(N_RecordID) from tbl_amc_machine_number", adrsb14)
Call doSqlSelect("select max(N_RecordID) from tbl_area", adrsa15)
Call doSqlSelect("select count(N_RecordID) from tbl_area", adrsb15)
Call doSqlSelect("select max(N_RecordID) from tbl_customer", adrsa16)
Call doSqlSelect("select count(N_RecordID) from tbl_customer", adrsb16)
Call doSqlSelect("select max(N_RecordID) from tbl_installation", adrsa17)
Call doSqlSelect("select count(N_RecordID) from tbl_installation", adrsb17)
Call doSqlSelect("select max(N_RecordID) from tbl_installation_failure", adrsa18)
Call doSqlSelect("select count(N_RecordID) from tbl_installation_failure", adrsb18)
Call doSqlSelect("select max(N_RecordID) from tbl_installation_oldconfiguration", adrsa19)
Call doSqlSelect("select count(N_RecordID) from tbl_installation_oldconfiguration", adrsb19)
Call doSqlSelect("select max(N_RecordID) from tbl_installtoamc", adrsa20)
Call doSqlSelect("select count(N_RecordID) from tbl_installtoamc", adrsb20)
Call doSqlSelect("select max(N_RecordID) from tbl_location", adrsa21)
Call doSqlSelect("select count(N_RecordID) from tbl_location", adrsb21)
Call doSqlSelect("select max(N_Record_Id_OLSR) from tbl_olsr_amc", adrsa22)
Call doSqlSelect("select count(N_Record_Id_OLSR) from tbl_olsr_amc", adrsb22)
Call doSqlSelect("select max(N_OLSR_AMC_Config_Sno) from tbl_olsr_amc_configuration", adrsa23)
Call doSqlSelect("select count(N_OLSR_AMC_Config_Sno) from tbl_olsr_amc_configuration", adrsb23)
Call doSqlSelect("select max(N_RecordId) from Tbl_Upgradation", adrsa24)
Call doSqlSelect("select count(N_RecordID) from Tbl_Upgradation", adrsb24)
Call doSqlSelect("select max(N_RecordId) from Tbl_Installation_Part_Configuration", adrsa25)
Call doSqlSelect("select count(N_RecordID) from Tbl_Installation_Part_Configuration", adrsb25)
'call dosqlselect rs = db.Execute("select T_Sourceid as sourceid from Tbl_source")
'Dim straa, strbb As String
Me.Refresh
ProgressBar.Refresh
straa = "insert into logfile_download ( process_date, source, ho_customer_nr," & _
        "ho_customer_lno, sector_table_nr, sector_table_lno, segment_table_nr," & _
        "segment_table_lno, Tbl_country_nr, Tbl_country_lno, tbl_machine_model_nr," & _
        " tbl_machine_model_lno, Tbl_machine_type_nr, Tbl_machine_type_lno, Tbl_region_nr," & _
        " Tbl_region_lno, Tbl_state_nr, Tbl_state_lno, Tbl_vendor_nr, Tbl_vendor_lno)" & _
        "values(" & glblDateConnect & Date & glblDateConnect & ",'" & Trim(udtsourceInfo.strSourceID) & "'," & _
        "" & IIf(IsNull(adrsa1(0)) = True, 0, adrsa1(0)) & "," & IIf(IsNull(adrsb1(0)) = True, 0, adrsb1(0)) & " ," & _
        "" & IIf(IsNull(adrsa2(0)) = True, 0, adrsa2(0)) & "," & IIf(IsNull(adrsb2(0)) = True, 0, adrsb2(0)) & "," & _
        "" & IIf(IsNull(adrsa3(0)) = True, 0, adrsa3(0)) & "," & IIf(IsNull(adrsb3(0)) = True, 0, adrsb3(0)) & "," & _
        "" & IIf(IsNull(adrsa4(0)) = True, 0, adrsa4(0)) & "," & IIf(IsNull(adrsb4(0)) = True, 0, adrsb4(0)) & "," & _
        "" & IIf(IsNull(adrsa5(0)) = True, 0, adrsa5(0)) & "," & IIf(IsNull(adrsb5(0)) = True, 0, adrsb5(0)) & "," & _
        "" & IIf(IsNull(adrsa6(0)) = True, 0, adrsa6(0)) & "," & IIf(IsNull(adrsb6(0)) = True, 0, adrsa6(0)) & "," & _
        "" & IIf(IsNull(adrsa7(0)) = True, 0, adrsa7(0)) & "," & IIf(IsNull(adrsb7(0)) = True, 0, adrsb7(0)) & "," & _
        "" & IIf(IsNull(adrsa8(0)) = True, 0, adrsa8(0)) & "," & IIf(IsNull(adrsb8(0)) = True, 0, adrsb8(0)) & "," & _
        "" & IIf(IsNull(adrsa9(0)) = True, 0, adrsa9(0)) & "," & IIf(IsNull(adrsb9(0)) = True, 0, adrsa9(0)) & ")"
Me.Refresh
ProgressBar.Refresh
Call doSqlInsert(straa)
strbb = "insert into logfile_upload (process_date , source,tbl_amc_billing_nr, tbl_amc_billing_lno, tbl_amc_cofig_nr," & _
        "tbl_amc_cofig_lno, tbl_amc_contract_details_nr, tbl_amc_contract_details_lno, tbl_amc_location_nr, tbl_amc_location_lno," & _
        "tbl_amc_machine_number_nr, tbl_amc_machine_number_lno, tbl_area_nr, tbl_area_lno, tbl_customer_nr, tbl_customer_lno," & _
        "tbl_installation_nr, tbl_installation_lno, tbl_installation_failure_nr, tbl_installation_failure_lno, " & _
        "tbl_installation_oldconfiguration_nr, tbl_installation_oldconfiguration_lno, tbl_installtoamc_nr," & _
        "tbl_installtoamc_lno, tbl_location_nr, tbl_location_lno, tbl_olsr_amc_nr, tbl_olsr_amc_lno , tbl_olsr_amc_configuration_nr," & _
        "tbl_olsr_amc_configuration_lno,tbl_upgradation_nr,tbl_upgradation_lno,tbl_installation_part_configuration_nr," & _
        "tbl_installation_part_configuration_lno) values(" & glblDateConnect & Date & glblDateConnect & ",'" & Trim(rs!sourceid) & "'," & _
        "" & IIf(IsNull(adrsa10(0)) = True, 0, adrsa10(0)) & "," & IIf(IsNull(adrsb10(0)) = True, 0, adrsb10(0)) & "," & _
        "" & IIf(IsNull(adrsa11(0)) = True, 0, adrsa11(0)) & "," & IIf(IsNull(adrsb11(0)) = True, 0, adrsb11(0)) & "," & _
        "" & IIf(IsNull(adrsa12(0)) = True, 0, adrsa12(0)) & "," & IIf(IsNull(adrsb12(0)) = True, 0, adrsb12(0)) & "," & _
        "" & IIf(IsNull(adrsa13(0)) = True, 0, adrsa13(0)) & "," & IIf(IsNull(adrsb13(0)) = True, 0, adrsb13(0)) & "," & _
        "" & IIf(IsNull(adrsa14(0)) = True, 0, adrsa14(0)) & "," & IIf(IsNull(adrsb14(0)) = True, 0, adrsb14(0)) & "," & _
        "" & IIf(IsNull(adrsa15(0)) = True, 0, adrsa15(0)) & "," & IIf(IsNull(adrsb15(0)) = True, 0, adrsb15(0)) & "," & _
        "" & IIf(IsNull(adrsa16(0)) = True, 0, adrsa16(0)) & "," & IIf(IsNull(adrsb16(0)) = True, 0, adrsb16(0)) & "," & _
        "" & IIf(IsNull(adrsa17(0)) = True, 0, adrsa17(0)) & "," & IIf(IsNull(adrsb17(0)) = True, 0, adrsb17(0)) & "," & _
        "" & IIf(IsNull(adrsa18(0)) = True, 0, adrsa18(0)) & "," & IIf(IsNull(adrsb18(0)) = True, 0, adrsb18(0)) & "," & _
        "" & IIf(IsNull(adrsa19(0)) = True, 0, adrsa19(0)) & "," & IIf(IsNull(adrsb19(0)) = True, 0, adrsb19(0)) & "," & _
        "" & IIf(IsNull(adrsa20(0)) = True, 0, adrsa20(0)) & "," & IIf(IsNull(adrsb20(0)) = True, 0, adrsb20(0)) & "," & _
        "" & IIf(IsNull(adrsa21(0)) = True, 0, adrsa21(0)) & "," & IIf(IsNull(adrsb21(0)) = True, 0, adrsb21(0)) & "," & _
        "" & IIf(IsNull(adrsa22(0)) = True, 0, adrsa22(0)) & "," & IIf(IsNull(adrsb22(0)) = True, 0, adrsb22(0)) & "," & _
        "" & IIf(IsNull(adrsa23(0)) = True, 0, adrsa23(0)) & "," & IIf(IsNull(adrsb23(0)) = True, 0, adrsb23(0)) & "," & _
        "" & IIf(IsNull(adrsa24(0)) = True, 0, adrsa24(0)) & "," & IIf(IsNull(adrsb24(0)) = True, 0, adrsb24(0)) & "," & _
        "" & IIf(IsNull(adrsa25(0)) = True, 0, adrsa25(0)) & "," & IIf(IsNull(adrsb25(0)) = True, 0, adrsb25(0)) & ")"
Me.Refresh
ProgressBar.Refresh
Call doSqlInsert(strbb)
Dim prosdate
Call doSqlSelect("select process_date as prosdate from transfer_date_of_transactions_calculated_by_ho", adrstransdet)
prosdate = adrstransdet!prosdate
ProgressBar.Refresh
Me.Refresh
'adb1.Open "dsn=upload", "", ""
adcnupload.Execute ("delete from logfile_upload")
adcnupload.Execute ("delete from logfile_download")
Me.Refresh
ProgressBar.Refresh
ProgressBar.Value = ProgressBar.Value
Dim sourceid
'Set rs = db.Execute("select T_uploadpath as sourceid from Tbl_source")
'sourceid = Trim(rs!sourceid)
Call doSqlInsert("insert into logfile_upload IN '" & udtsourceInfo.strUploadPath & "' SELECT * From logfile_upload WHERE  rec_id= (select max(rec_id) from  logfile_upload)")
Me.Refresh
ProgressBar.Refresh
'db1.Close
'db.Close
End Function
Private Sub Form_Activate()
'frmprocessb4upload.Top = 100
'frmprocessb4upload.Left = 100
shsignal.Visible = False
Label3.Visible = False
End Sub

Private Sub Form_Load()
cmdProcess.Enabled = True
Label1.Visible = False
'Me.Left = 2250
'Me.Top = 2200
End Sub



