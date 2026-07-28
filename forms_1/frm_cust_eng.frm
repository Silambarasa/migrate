VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frm_cust_eng 
   BorderStyle     =   0  'None
   ClientHeight    =   6435
   ClientLeft      =   5805
   ClientTop       =   3735
   ClientWidth     =   6705
   LinkTopic       =   "Form1"
   Moveable        =   0   'False
   ScaleHeight     =   1515.902
   ScaleMode       =   0  'User
   ScaleWidth      =   3386.365
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Caption         =   "Save and Close"
      Height          =   375
      Left            =   3600
      TabIndex        =   12
      Top             =   6000
      Width           =   1815
   End
   Begin VB.CommandButton Command1 
      Caption         =   "X"
      Height          =   375
      Left            =   6120
      TabIndex        =   11
      Top             =   0
      Width           =   495
   End
   Begin MSComctlLib.ListView lst_view 
      Height          =   3255
      Left            =   120
      TabIndex        =   10
      Top             =   2640
      Width           =   6495
      _ExtentX        =   11456
      _ExtentY        =   5741
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      MousePointer    =   1
      NumItems        =   5
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "S.No"
         Object.Width           =   1746
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Text            =   "Engineer"
         Object.Width           =   5029
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   2
         Text            =   "Emp Code"
         Object.Width           =   5029
      EndProperty
      BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   3
         Text            =   "Location"
         Object.Width           =   5029
      EndProperty
      BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   4
         Text            =   "engcode"
         Object.Width           =   0
      EndProperty
   End
   Begin VB.CommandButton cmdsave_but 
      Caption         =   "Save"
      Height          =   375
      Left            =   2160
      TabIndex        =   9
      Top             =   6000
      Width           =   1215
   End
   Begin VB.TextBox txt_cont 
      Height          =   375
      Left            =   1800
      Locked          =   -1  'True
      TabIndex        =   7
      Top             =   600
      Width           =   3975
   End
   Begin MSComctlLib.ListView lsteng 
      Height          =   3255
      Left            =   120
      TabIndex        =   6
      Top             =   2640
      Width           =   6495
      _ExtentX        =   11456
      _ExtentY        =   5741
      MultiSelect     =   -1  'True
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      MousePointer    =   1
      NumItems        =   5
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "S.No"
         Object.Width           =   1746
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Text            =   "Engineer"
         Object.Width           =   5029
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   2
         Text            =   "Emp Code"
         Object.Width           =   5029
      EndProperty
      BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   3
         Text            =   "Location"
         Object.Width           =   5029
      EndProperty
      BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   4
         Text            =   "ecode"
         Object.Width           =   0
      EndProperty
   End
   Begin VB.CommandButton cmdget_eng 
      Caption         =   "Get"
      Height          =   375
      Left            =   2880
      TabIndex        =   5
      Top             =   2160
      Width           =   1215
   End
   Begin VB.TextBox txt_emp 
      Height          =   375
      Left            =   1800
      TabIndex        =   4
      Top             =   1560
      Width           =   3975
   End
   Begin VB.TextBox txt_eng 
      Height          =   375
      Left            =   1800
      TabIndex        =   3
      Top             =   1080
      Width           =   3975
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Contract No"
      Height          =   195
      Left            =   480
      TabIndex        =   8
      Top             =   720
      Width           =   855
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Employee Code"
      Height          =   195
      Left            =   480
      TabIndex        =   2
      Top             =   1680
      Width           =   1110
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Engineer Name"
      Height          =   195
      Left            =   480
      TabIndex        =   1
      Top             =   1200
      Width           =   1095
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Customer Engineer Selection"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00004080&
      Height          =   300
      Left            =   1800
      TabIndex        =   0
      Top             =   120
      Width           =   3105
   End
End
Attribute VB_Name = "frm_cust_eng"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim reccnt As Integer
Private Sub cmdsave_but_Click()
call_save
End Sub
Private Sub call_save()
If lsteng.ListItems.count > 0 Then
For i = 1 To reccnt
If lsteng.ListItems.Item(i).Selected = True Then
'MsgBox lsteng.ListItems.Item(i).SubItems(1) 'engname
'MsgBox lsteng.ListItems.Item(i).SubItems(2) 'empcode
'MsgBox lsteng.ListItems.Item(i).SubItems(3) 'location
'MsgBox lsteng.ListItems.Item(i).SubItems(4) 'engcode
'adcnDb.Execute "insert into tbl_cust_eng(contno,engname,engcode,empcode,location,updt) values('" & txt_cont.Text & "','" & lsteng.ListItems.Item(i).SubItems(1) & "','" & lsteng.ListItems.Item(i).SubItems(4) & "','" & lsteng.ListItems.Item(i).SubItems(2) & "','" & lsteng.ListItems.Item(i).SubItems(3) & "','" & Format(Now, "yyyy-MM-dd") & "')"
adcnDb.Execute "insert into tbl_cust_eng(contno,engname,engcode,empcode,location,updt) select '" & txt_cont.Text & "','" & lsteng.ListItems.Item(i).SubItems(1) & "','" & lsteng.ListItems.Item(i).SubItems(4) & "','" & lsteng.ListItems.Item(i).SubItems(2) & "','" & lsteng.ListItems.Item(i).SubItems(3) & "','" & Format(Now, "yyyy-MM-dd") & "' from tbl_source where '" & txt_cont.Text & "'+'" & lsteng.ListItems.Item(i).SubItems(4) & "' not in(select contno+engcode from tbl_cust_eng where engcode='" & lsteng.ListItems.Item(i).SubItems(4) & "')"
End If
Next i
End If
lsteng.ListItems.Clear
loaddata
End Sub
Private Sub Command1_Click()
Unload Me
End Sub

Private Sub Command2_Click()
call_save
Unload Me
Call frmAMC.after_eng
End Sub

Private Sub Form_Load()
Call doFormSettings(Me)
txt_cont.Text = outcont
   lst_view.Visible = True
   lsteng.ListItems.Clear
   loaddata
End Sub
Private Sub loaddata()
Dim rsget As New ADODB.Recordset
Dim lstItem  As ListItem

rsget.Open "select * from tbl_cust_eng where contno='" & txt_cont.Text & "' order by location,engname", adcnDb, adOpenKeyset

lst_view.ListItems.Clear
If rsget.RecordCount > 0 Then
lsteng.Visible = False
   lst_view.Visible = True
   rsget.MoveFirst
   Do Until rsget.EOF
      With lst_view
           Set lstItem = .ListItems.Add(, , rsget.AbsolutePosition)
           If Not IsNull(rsget("engname")) Then lstItem.SubItems(1) = rsget("engname")
           If Not IsNull(rsget("empcode")) Then lstItem.SubItems(2) = rsget("empcode")
           If Not IsNull(rsget("location")) Then lstItem.SubItems(3) = rsget("location")
           If Not IsNull(rsget("engcode")) Then lstItem.SubItems(4) = rsget("engcode")
           
           rsget.MoveNext
           
      End With
   Loop
Else
   'MsgBox "No Data Found!", vbInformation, "HOCSMS"
   'lsteng.Visible = False
   'lst_view.Visible = True
End If
rsget.Close
Set rsget = Nothing
Set lstItem = Nothing

End Sub
Private Sub cmdget_eng_Click()
loadlist
End Sub
Private Sub loadlist()
Dim rseng As New ADODB.Recordset
Dim strtbl As String
Dim lstItem  As ListItem

strtbl = "engtbl" + CStr(Hour(Now)) + CStr(Minute(Now)) + CStr(Second(Now)) + CStr(Day(Now)) + CStr(Month(Now)) + CStr(Year(Now))
adcnDb.Execute "create table " + strtbl + "(engname varchar(100),empcode varchar(30),engcode varchar(30),loc varchar(50),sid varchar(10))"
adcnDb.Execute "insert into " + strtbl + "(engname,empcode,engcode,sid) select t_engineername,t_employeecode,t_engineercode,t_sourceid from tbl_engineer where t_engineername like '" & txt_eng.Text & "%' and t_employeecode like '%" & txt_emp.Text & "%' and t_isonjob='A' and t_sourceid in(select distinct b.acode from tbl_amc_detail_ho a,tbl_eng_loc b where a.n_recordid in(select n_recordid from tbl_amc_header_ho where t_amccontractnumber='" & txt_cont.Text & "') and a.t_supportingareacode=b.acode)"
adcnDb.Execute "insert into " + strtbl + "(engname,empcode,engcode,sid) select t_engineername,t_employeecode,t_engineercode,t_sourceid from tbl_engineer where t_engineername like '" & txt_eng.Text & "%' and t_employeecode like '%" & txt_emp.Text & "%' and t_isonjob='A' and t_sourceid in(select distinct replace(substring(sid,7,len(sid)),'''','') from tbl_amc_detail_ho a,tbl_eng_loc b where a.n_recordid in(select n_recordid from tbl_amc_header_ho where t_amccontractnumber='" & txt_cont.Text & "') and a.t_supportingareacode=b.acode)"
adcnDb.Execute "update " & strtbl & " set loc=b.t_aname from " & strtbl & " a,tbl_eng_loc b where a.sid=b.acode"
adcnDb.Execute "update " & strtbl & " set loc=b.t_aname from " & strtbl & " a,tbl_eng_loc b where a.sid=b.acode1"

rseng.Open "select * from " & strtbl & " order by loc,engname", adcnDb, adOpenKeyset
reccnt = rseng.RecordCount
lsteng.ListItems.Clear
If rseng.RecordCount > 0 Then
lsteng.Visible = True
   lst_view.Visible = False
   rseng.MoveFirst
   Do Until rseng.EOF
      With lsteng
           Set lstItem = .ListItems.Add(, , rseng.AbsolutePosition)
           If Not IsNull(rseng("engname")) Then lstItem.SubItems(1) = rseng("engname")
           If Not IsNull(rseng("empcode")) Then lstItem.SubItems(2) = rseng("empcode")
           If Not IsNull(rseng("loc")) Then lstItem.SubItems(3) = rseng("loc")
           If Not IsNull(rseng("engcode")) Then lstItem.SubItems(4) = rseng("engcode")
           
           rseng.MoveNext
           
      End With
   Loop
Else
   MsgBox "No Data Found!", vbInformation, "HOCSMS"
   lsteng.Visible = False
   lst_view.Visible = True
End If
rseng.Close
Set rseng = Nothing
Set lstItem = Nothing
adcnDb.Execute "drop table " & strtbl

End Sub


