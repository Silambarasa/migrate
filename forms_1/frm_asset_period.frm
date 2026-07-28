VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frm_asset_period 
   BorderStyle     =   0  'None
   ClientHeight    =   6420
   ClientLeft      =   5805
   ClientTop       =   3735
   ClientWidth     =   8565
   LinkTopic       =   "Form1"
   Moveable        =   0   'False
   ScaleHeight     =   1512.368
   ScaleMode       =   0  'User
   ScaleWidth      =   4325.759
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txt_mno 
      Height          =   405
      Left            =   1920
      Locked          =   -1  'True
      TabIndex        =   19
      Top             =   1920
      Width           =   6375
   End
   Begin MSComCtl2.DTPicker dt_startdt 
      Height          =   375
      Left            =   1920
      TabIndex        =   15
      Top             =   4320
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      CustomFormat    =   "dd/MMM/yyyy"
      Format          =   59899907
      CurrentDate     =   41187
   End
   Begin VB.TextBox txt_row 
      Height          =   405
      Left            =   1920
      Locked          =   -1  'True
      TabIndex        =   13
      Top             =   120
      Visible         =   0   'False
      Width           =   6375
   End
   Begin VB.TextBox txt_supp 
      Height          =   405
      Left            =   1920
      Locked          =   -1  'True
      TabIndex        =   11
      Top             =   3120
      Width           =   6375
   End
   Begin VB.TextBox txt_cust 
      Height          =   405
      Left            =   1920
      Locked          =   -1  'True
      TabIndex        =   9
      Top             =   3720
      Width           =   6375
   End
   Begin VB.TextBox txt_conf 
      Height          =   405
      Left            =   1920
      Locked          =   -1  'True
      TabIndex        =   7
      Top             =   2520
      Width           =   6375
   End
   Begin VB.CommandButton cmd_cancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3720
      TabIndex        =   6
      Top             =   5640
      Width           =   1335
   End
   Begin VB.CommandButton cmd_upd 
      Caption         =   "Update"
      Height          =   375
      Left            =   2040
      TabIndex        =   5
      Top             =   5640
      Width           =   1335
   End
   Begin VB.TextBox txt_model 
      Height          =   405
      Left            =   1920
      Locked          =   -1  'True
      TabIndex        =   4
      Top             =   1320
      Width           =   6375
   End
   Begin VB.TextBox txt_cont 
      Height          =   405
      Left            =   1920
      Locked          =   -1  'True
      TabIndex        =   3
      Top             =   720
      Width           =   6375
   End
   Begin MSComCtl2.DTPicker dt_enddt 
      Height          =   375
      Left            =   1920
      TabIndex        =   17
      Top             =   4920
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      CustomFormat    =   "dd/MMM/yyyy"
      Format          =   59899907
      CurrentDate     =   41187
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00008000&
      BorderWidth     =   3
      X1              =   60.606
      X2              =   4242.425
      Y1              =   113.074
      Y2              =   113.074
   End
   Begin VB.Shape Shape11 
      BorderColor     =   &H00008000&
      BorderWidth     =   2
      Height          =   6105
      Left            =   120
      Top             =   120
      Width           =   8310
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      Caption         =   "Machine Sr.No"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   240
      TabIndex        =   20
      Top             =   1920
      Width           =   1530
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      Caption         =   "End Date"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   240
      TabIndex        =   18
      Top             =   4920
      Width           =   975
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      Caption         =   "Start Date"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   240
      TabIndex        =   16
      Top             =   4320
      Width           =   1050
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      Caption         =   "rowid"
      Height          =   195
      Left            =   360
      TabIndex        =   14
      Top             =   120
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Supporting Area"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   240
      TabIndex        =   12
      Top             =   3120
      Width           =   1695
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Customer Area"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   240
      TabIndex        =   10
      Top             =   3720
      Width           =   1545
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Configuration"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   240
      TabIndex        =   8
      Top             =   2520
      Width           =   1380
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Model Name"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   240
      TabIndex        =   2
      Top             =   1320
      Width           =   1335
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Contract No"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   240
      TabIndex        =   1
      Top             =   720
      Width           =   1230
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Change Asset Period"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00004080&
      Height          =   300
      Left            =   3240
      TabIndex        =   0
      Top             =   120
      Width           =   2550
   End
End
Attribute VB_Name = "frm_asset_period"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmb_coll_Click()
If cmb_coll.Text = "Yes" Then
Label5.Visible = True
brdt.Visible = True
End If
If cmb_coll.Text = "No" Then
Label5.Visible = False
brdt.Visible = False
End If

End Sub

Private Sub cmb_coll_KeyPress(KeyAscii As Integer)
KeyAscii = 0
End Sub

Private Sub cmd_cancel_Click()
Unload Me
End Sub

Private Sub cmd_inv_Click()
Dim getinv As New ADODB.Recordset
'getinv.Open "select t_invoiceno from pra_billing where t_contractnumber='" & txt_cont.Text & "' and N_Balanceamount > 0 order by t_invoiceno", adcnDb, adOpenKeyset
'And (a.N_InvoiceAmount>(h.n_otherded+a.N_Paidamount) or h.t_depositAmt > 0) And a.T_ContractNumber=h.T_ContractNumber And a.T_InvoiceNo=h.T_InvoiceNo
'getinv.Open " select t_invoiceno from pra_billing where t_contractnumber='" & txt_cont.Text & "' and N_Balanceamount > 0 and t_contractnumber not in( select distinct T_ContractNumber from Pra_details_Ho)  union select a.t_invoiceno from pra_billing as a,Pra_details_Ho AS h where a.t_contractnumber='" & txt_cont.Text & "' And (a.N_InvoiceAmount>(h.n_otherded+a.N_Paidamount) or h.t_depositAmt > 0) And a.T_ContractNumber=h.T_ContractNumber And a.T_InvoiceNo=h.T_InvoiceNo order by a.t_invoiceno", adcnDb, adOpenKeyset

strqry = "SELECT distinct a.T_InvoiceNo as invno FROM pra_billing AS a where a.t_contractnumber='" & txt_cont.Text & "' and a.N_Balanceamount > 0 and (a.T_ContractNumber+a.T_InvoiceNo) not in (select (T_ContractNumber+T_InvoiceNo) " & _
 " from Pra_details_Ho) Union "

strqry = strqry + " SELECT distinct a.T_InvoiceNo as invno FROM pra_billing AS a,Pra_details_Ho AS h where a.t_contractnumber='" & txt_cont.Text & "' and (a.N_InvoiceAmount>(h.n_otherded+a.N_Paidamount) or h.t_depositAmt > 0) And a.T_ContractNumber=h.T_ContractNumber And a.T_InvoiceNo=h.T_InvoiceNo "

'strqry = strqry + " SELECT distinct a.T_InvoiceNo as invno FROM pra_billing AS a,Pra_details_Ho AS h where a.t_contractnumber='" & txt_cont.Text & "' and a.N_InvoiceAmount = (h.n_otherded+a.N_Paidamount) And a.T_ContractNumber=h.T_ContractNumber And a.T_InvoiceNo=h.T_InvoiceNo "

getinv.Open strqry, adcnDb, adOpenKeyset

txt_invno.Clear
If getinv.RecordCount = 0 Then
MsgBox "No BR", vbInformation, "HO"
End If
Do While Not getinv.EOF = True
txt_invno.AddItem getinv(0)
getinv.MoveNext
Loop
getinv.Close
End Sub

Private Sub cmd_upd_Click()

' 2012-10-05 00:00:00.000
Dim dtchk1 As String
dtchk1 = ""
Dim dtchk2 As String
dtchk2 = ""
dtchk1 = Format(dt_startdt.Value, "yyyy-MM-dd") & " 00:00:00.000"
dtchk2 = Format(dt_enddt.Value, "yyyy-MM-dd") & " 00:00:00.000"
'MsgBox CDate(dtchk1) & " and " & CDate(dtchk2)
If dtchk1 > dtchk2 Then
MsgBox "Start date should be less than end date!", vbInformation, "HO-CSMS"
Exit Sub
Else
'MsgBox "2"
End If
frmAMC.msfEntryDtl.row = txt_row
frmAMC.msfEntryDtl.Col = 40
frmAMC.msfEntryDtl.TextMatrix(txt_row.Text, 40) = Format(dt_startdt.Value, "dd/MMM/yyyy")
frmAMC.msfEntryDtl.TextMatrix(txt_row.Text, 41) = Format(dt_enddt.Value, "dd/MMM/yyyy")
frmAMC.msfEntryDtl.row = txt_row
frmAMC.msfEntryDtl.Col = 40
'frmAMC.msfEntryDtl.RowSel = txt_row
frmAMC.msfEntryDtl.ColSel = 41

frmAMC.msfEntryDtl.SetFocus
Unload Me
'End If
'
'
'
'Dim corr As New ADODB.Recordset
'corr.Open "select t_contractnumber from pra_billing where t_contractnumber='" & txt_cont.Text & "'", adcnDb, adOpenKeyset
'Dim cstrs As String
'cstrs = ""
'cstrs = "ella"
'Do While Not corr.EOF = True
'cstrs = "erukku"
'corr.MoveNext
'Loop
'corr.Close
'If cstrs = "ella" Then
'MsgBox "This Contract Number Not exist in Billing details!", vbInformation, "HO-CSMS"
'txt_cont.SetFocus
'Exit Sub
'End If
'
'Dim corr1 As New ADODB.Recordset
'corr1.Open "select * from pra_billing where t_contractnumber='" & txt_cont.Text & "' and t_invoiceno='" & txt_invno.Text & "'", adcnDb, adOpenKeyset
'Dim cstrs1 As String
'cstrs1 = ""
'cstrs1 = "ella"
'Do While Not corr1.EOF = True
'cstrs1 = "erukku"
'corr1.MoveNext
'Loop
'corr1.Close
'If cstrs1 = "ella" Then
'MsgBox "This Invoice No Not Exist For This Contract Number in Billing details!", vbInformation, "HO-CSMS"
'txt_invno.SetFocus
'Exit Sub
'End If
'adcnDb.Execute "update pra_billing set brstat='" & txt_brstat.Text & "',brdate='" & Format(brdt, "yyyy-MM-dd") & "',acct_mgr='" & txt_acct_mgr.Text & "',coll_yn='" & cmb_coll.Text & "' where t_contractnumber='" & txt_cont.Text & "' and t_invoiceno='" & txt_invno.Text & "'"
'MsgBox "BR Status Successfully Updated!", vbInformation, "HO-CSMS"
'txt_brstat = ""
'brdt = Date
'txt_acct_mgr = ""
'cmb_coll.ListIndex = -1
'txt_cont = ""
'txt_invno = ""
'Unload Me
End Sub

Private Sub Form_Load()
dt_startdt.Value = Format(Now, "dd/MMM/yyyy")
dt_enddt.Value = Format(Now, "dd/MMM/yyyy")
End Sub

Private Sub txt_cont_LostFocus()
'adcnDb.Execute "update pra_billing set brstat='" & txt_brstat.Text & "',brdate='" & Format(brdt, "yyyy-MM-dd") & "',acct_mgr='" & txt_acct_mgr.Text & "',coll_yn='" & cmb_coll.Text & "' where t_contractnumber='" & txt_cont.Text & "' and t_invoiceno='" & txt_invno.Text & "'"

Dim strsql As String
Dim adrschk As New ADODB.Recordset
strsql = "select * from pra_billing where t_contractnumber ='" & txt_cont & "'"
Call doSqlSelect(strsql, adrschk)
If adrschk.RecordCount > 0 Then
If adrschk!acct_mgr <> "" Then txt_acct_mgr = adrschk!acct_mgr
If adrschk!brstat <> "" Then txt_brstat = adrschk!brstat
If adrschk!coll_yn <> "" Then cmb_coll.Text = adrschk!coll_yn
If IsDate(adrschk!brdate) Then brdt = adrschk!brdate
't_invoiceno
If adrschk!t_invoiceno <> "" Then txt_invno = adrschk!t_invoiceno

End If

End Sub

Private Sub txt_invno_KeyPress(KeyAscii As Integer)
KeyAscii = 0
End Sub


