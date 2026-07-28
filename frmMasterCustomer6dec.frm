VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmMasterCustomer 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7200
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10785
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7200
   ScaleWidth      =   10785
   Begin VB.Frame fraCustName 
      BorderStyle     =   0  'None
      Height          =   2415
      Left            =   1440
      TabIndex        =   12
      Top             =   2280
      Visible         =   0   'False
      Width           =   5655
      Begin VB.TextBox txtParGrp 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1560
         TabIndex        =   9
         Tag             =   "Manager's Name"
         Top             =   1320
         Width           =   3600
      End
      Begin VB.TextBox txtCode 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   1560
         Locked          =   -1  'True
         TabIndex        =   7
         Tag             =   "Country Name"
         Top             =   600
         Width           =   1215
      End
      Begin VB.TextBox txtName 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   8
         Tag             =   "Customer Name"
         Top             =   960
         Width           =   3855
      End
      Begin VB.CommandButton cmdCustCancel 
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   315
         Left            =   4440
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   1800
         Width           =   975
      End
      Begin VB.CommandButton cmdCustOK 
         Caption         =   "Ok"
         Height          =   315
         Left            =   3360
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   1800
         Width           =   975
      End
      Begin VB.Label lblName 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Parent Group"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   240
         TabIndex        =   19
         Top             =   1335
         Width           =   1290
      End
      Begin VB.Label lblCode 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cust ID"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   240
         TabIndex        =   18
         Top             =   615
         Width           =   735
      End
      Begin VB.Label lblArea 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cust Name"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   240
         TabIndex        =   17
         Top             =   982
         Width           =   1065
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   3
         Left            =   1440
         TabIndex        =   16
         Top             =   1005
         Width           =   105
      End
      Begin VB.Label lblTitleArea 
         BackStyle       =   0  'Transparent
         Caption         =   "INSERT"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   2400
         TabIndex        =   15
         Top             =   240
         Width           =   855
      End
      Begin VB.Shape Shape3 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   2145
         Left            =   120
         Top             =   120
         Width           =   5415
      End
      Begin VB.Image imHelpParGroup 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   5160
         Stretch         =   -1  'True
         Top             =   1320
         Width           =   255
      End
   End
   Begin VB.Frame fraPanel 
      BorderStyle     =   0  'None
      Height          =   6855
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8895
      Begin VB.CommandButton cmdAction 
         Caption         =   "Insert"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   0
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   360
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Modify"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   1
         Left            =   1545
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   360
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Delete"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   3090
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   360
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Print"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   4
         Left            =   6180
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   360
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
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
         Height          =   255
         Index           =   5
         Left            =   7725
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   360
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "View"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   3
         Left            =   4635
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   360
         Width           =   1000
      End
      Begin MSComctlLib.ListView lvwCustomer 
         Height          =   6135
         Left            =   0
         TabIndex        =   10
         Top             =   720
         Width           =   8775
         _ExtentX        =   15478
         _ExtentY        =   10821
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   5
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Text            =   "Sr.No"
            Object.Width           =   1235
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "Customer Id"
            Object.Width           =   2646
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "Customer Name"
            Object.Width           =   5292
         EndProperty
         BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   3
            Text            =   "HO Customer Name"
            Object.Width           =   5292
         EndProperty
         BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   4
            Text            =   "HoCustCode"
            Object.Width           =   0
         EndProperty
      End
      Begin VB.Label lblFormHeading 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "CUSTOMER MASTER LIST"
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   0
         TabIndex        =   11
         Top             =   0
         Width           =   8835
      End
   End
End
Attribute VB_Name = "frmMasterCustomer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Program for Area Manager Form
'Date Created  :    07-Dec-2002
'Programmer    :    Joseph John

Option Explicit
Dim strMode As String

Private Sub cmdAction_Click(Index As Integer)
Dim strMsg As String
Call doEnable(True)
Call doClear(Me)
txtParGrp.Tag = ""

    Select Case Index
           Case 0
                strMode = "INSERT"
                
           Case 1
                strMode = "MODIFY"
                If lvwCustomer.SelectedItem Is Nothing Then Exit Sub
                Call doLoadrecord
                
           Case 2
                strMode = "DELETE"
                If lvwCustomer.SelectedItem Is Nothing Then Exit Sub
                strMsg = MsgBox("Do You Want To Delete The Record", vbYesNo, "CSMS")
                If strMsg = vbYes Then Call doDeleterecord
                Exit Sub
                   
           Case 3
                strMode = "VIEW"
                If lvwCustomer.SelectedItem Is Nothing Then Exit Sub
                Call doLoadrecord
                Call doEnable(False)
                
           Case 4
                strMode = "PRINT"
                Exit Sub
                
           Case 5
                Unload Me
                Exit Sub
     End Select
     
Call doLockfrm(Me)
fraCustName.Visible = True
fraCustName.Enabled = True
lblTitleArea.Caption = strMode

End Sub

Private Function doDeleterecord()
Dim adrsCustomer As New ADODB.Recordset
Dim strsql As String
    
    strsql = "Select T_CustCode from tbl_installation where  T_CustCode = '" & lvwCustomer.SelectedItem.SubItems(1) & "'"
    Call doSqlSelect(strsql, adrsCustomer)
    
    If adrsCustomer.RecordCount > 0 Then
       Call doMsgDisplay("ASSL9999", "Reference Exist In Installation - Can't Be Deleted")
       Exit Function
    End If
    
    strsql = "Select T_CustCode from Tbl_Amc_Header where  T_CustCode = '" & lvwCustomer.SelectedItem.SubItems(1) & "'"
    Call doSqlSelect(strsql, adrsCustomer)
    
    If adrsCustomer.RecordCount > 0 Then
       Call doMsgDisplay("ASSL9999", "Reference Exist In AMC - Can't Be Deleted")
       Exit Function
    End If
           
    strsql = "Select T_CustCode from Tbl_CallHeader where  T_CustCode = '" & lvwCustomer.SelectedItem.SubItems(1) & "'"
    Call doSqlSelect(strsql, adrsCustomer)
    
    If adrsCustomer.RecordCount > 0 Then
       Call doMsgDisplay("ASSL9999", "Reference Exist In CallHandling - Can't Be Deleted")
       Exit Function
    End If
    
    strsql = "Delete from tbl_custname where T_CustCode = '" & lvwCustomer.SelectedItem.SubItems(1) & "'"
    Call doSqlDelete(strsql)
    
    strsql = "Delete from tbl_customer where T_CustCode = '" & lvwCustomer.SelectedItem.SubItems(1) & "'"
    Call doSqlDelete(strsql)
        
    Call doMsgDisplay("ASSL2026")
    Call doLoadList
    
End Function

Private Function doLoadrecord()
    txtCode = lvwCustomer.SelectedItem.SubItems(1)
    txtName = lvwCustomer.SelectedItem.SubItems(2)
    txtParGrp = lvwCustomer.SelectedItem.SubItems(3)
    txtParGrp.Tag = lvwCustomer.SelectedItem.SubItems(4)
End Function


Private Function doEnable(blnFlag As Boolean)

'    txtCode.Enabled = blnFlag
    txtName.Enabled = blnFlag
    txtParGrp.Enabled = blnFlag
    
End Function

Private Sub cmdCustCancel_Click()
    fraCustName.Visible = False
    Call doUnlockfrm(Me)
End Sub

Private Sub cmdCustOK_Click()
    If Trim(txtName) = "" Then
       Call doMsgDisplay("ASSL2009", "Customer Name", "Empty")
       Exit Sub
    End If
    If strMode = "VIEW" Then
       Call doUnlockfrm(Me)
       fraCustName.Visible = False
       Exit Sub
    End If
    
    If dodbUpdate Then
       fraCustName.Visible = False
       fraCustName.Enabled = False
       Call doLoadList
       Call doUnlockfrm(Me)
'       If strMode = "INSERT" Then Call doMsgDisplay("ASSL2023")
'       If strMode = "MODIFY" Then Call doMsgDisplay("ASSL2024")
       
    End If
End Sub

Private Function dodbUpdate() As Boolean
Dim strsql As String
    
    Select Case strMode
           Case "INSERT"
             Call doDocgen("CUST", True)
             txtCode = udtdocInfo.docNo
             
             strsql = " Insert InTo tbl_CustName (n_recordid,T_CustCode,ho_custcode, " & _
             " T_CustName,T_sourceid,D_updateddate,T_usercontrolid,T_Activestatus ) VALUES ( " & _
             " " & udtdocInfo.docRecordNo & ",'" & udtdocInfo.docNo & "'," & _
             " '" & txtParGrp.Tag & "','" & Trim(txtName) & "','" & udtsourceInfo.strSourceID & "'," & _
             " " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " ," & _
             " '" & udtUserInfo.userId & "','0')"
                        
             If doSqlInsert(strsql) Then
                Call doMsgDisplay("ASSL2023")
             Else
                Call doMsgDisplay("ASSL2016")
                dodbUpdate = False
                Exit Function
             End If
             
           Case "MODIFY"
             strsql = " Update  tbl_CustName  Set  ho_custcode = '" & txtParGrp.Tag & "', " & _
             "  T_CustName = '" & Trim(txtName) & "', " & _
             "  D_updateddate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " ," & _
             "  T_usercontrolid  = '" & udtUserInfo.userId & "' Where  T_CustCode  ='" & txtCode & "' "
             
             Call doSqlUpdate(strsql)
             
             strsql = " Update tbl_Customer Set ho_custcode='" & txtParGrp.Tag & "'," & _
             " T_CustName='" & Trim(txtName) & "' Where  T_CustCode  ='" & txtCode & "' "
                
             Call doSqlUpdate(strsql)
             
    End Select
    dodbUpdate = True

End Function


Private Sub Form_Load()
    Call doFormSettings(Me)
    Call doLoadList
End Sub

Private Function doLoadList()
Dim adrsRecord As New ADODB.Recordset
Dim lstItem  As ListItem
Dim strsql As String
    strsql = " Select a.T_CustCode,a.T_CustName,a.ho_custcode,b.ho_custname as hocust FROM  " & _
             " tbl_CustName as a,ho_customer as b Where a.ho_custcode=b.ho_custcode " & _
             " UNION  " & _
             " Select a.T_CustCode,a.T_CustName,a.ho_custcode,'' as hocust FROM  " & _
             " tbl_CustName as a Where (a.ho_custcode ='' Or a.ho_custcode Is Null) " & _
             " order by T_CustCode "

    Call doSqlSelect(strsql, adrsRecord)
    If adrsRecord.RecordCount > 0 Then
       adrsRecord.MoveFirst
       lvwCustomer.ListItems.Clear
       If adrsRecord.RecordCount > 0 Then
          adrsRecord.MoveFirst
          Do Until adrsRecord.EOF
             With lvwCustomer
                  Set lstItem = .ListItems.Add(, , adrsRecord.AbsolutePosition)
                  If Not IsNull(adrsRecord("T_CustCode")) Then lstItem.SubItems(1) = adrsRecord("T_CustCode")
                  If Not IsNull(adrsRecord("T_CustName")) Then lstItem.SubItems(2) = adrsRecord("T_CustName")
                  If Not IsNull(adrsRecord("hocust")) Then lstItem.SubItems(3) = adrsRecord("hocust")
                  If Not IsNull(adrsRecord("ho_custcode")) Then lstItem.SubItems(4) = adrsRecord("ho_custcode")
                  
             End With
             adrsRecord.MoveNext
          Loop
       End If
    End If
    
Set adrsRecord = Nothing
Set lstItem = Nothing
End Function

Private Sub imHelpParGroup_Click()
    Call doSelParGroup(True)
End Sub

Private Function doSelParGroup(blnFlag As Boolean)
Dim strsql As String
    strsql = " Select ho_custname,ho_custcode FROM ho_customer Order By ho_custname "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Parent Customer List", Replace(Trim(txtParGrp), "'", "''"), blnFlag)
    txtParGrp = strSelName
    txtParGrp.Tag = strSelCode
    
End Function

Private Sub lvwCustomer_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
   lvwCustomer.SortKey = ColumnHeader.Index - 1
   lvwCustomer.Sorted = True
End Sub

Private Sub txtName_Validate(Cancel As Boolean)
    If isExists("tbl_CustName", "T_CustName", Trim(txtName), " AND T_CustCode<> '" & Trim(txtCode) & "'", True) Then Cancel = True
End Sub

Private Sub txtParGrp_Validate(Cancel As Boolean)
    If Trim(txtParGrp) <> "" Then Call doSelParGroup(False)
    If Trim(txtParGrp) = "" Then txtParGrp.Tag = ""
End Sub
