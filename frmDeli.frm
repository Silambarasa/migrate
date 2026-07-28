VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmDeli 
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
      TabIndex        =   10
      Top             =   2400
      Visible         =   0   'False
      Width           =   5655
      Begin VB.TextBox txtCode 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   1920
         Locked          =   -1  'True
         TabIndex        =   6
         Tag             =   "Country Name"
         Top             =   840
         Width           =   1215
      End
      Begin VB.TextBox txtName 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1920
         MaxLength       =   50
         TabIndex        =   7
         Tag             =   "Customer Name"
         Top             =   1200
         Width           =   3495
      End
      Begin VB.CommandButton cmdCustCancel 
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   315
         Left            =   2760
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   1800
         Width           =   975
      End
      Begin VB.CommandButton cmdCustOK 
         Caption         =   "Ok"
         Height          =   315
         Left            =   1680
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   1800
         Width           =   975
      End
      Begin VB.Label lblCode 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Deliverable ID"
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
         TabIndex        =   16
         Top             =   855
         Width           =   1350
      End
      Begin VB.Label lblArea 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Deliverable Name"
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
         TabIndex        =   15
         Top             =   1215
         Width           =   1680
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   3
         Left            =   1440
         TabIndex        =   14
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
         TabIndex        =   13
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
         Left            =   6045
         Style           =   1  'Graphical
         TabIndex        =   5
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
      Begin MSComctlLib.ListView lvwdeli 
         Height          =   6135
         Left            =   0
         TabIndex        =   8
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
         NumItems        =   3
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Text            =   "Sr.No"
            Object.Width           =   1235
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "Deliverable Id"
            Object.Width           =   2646
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "Deliverable Name"
            Object.Width           =   5292
         EndProperty
      End
      Begin VB.Label lblFormHeading 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Deliverables  List"
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   0
         TabIndex        =   9
         Top             =   0
         Width           =   8835
      End
   End
End
Attribute VB_Name = "frmDeli"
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
'txtParGrp.Tag = ""

    Select Case Index
           Case 0
                strMode = "INSERT"
                
           Case 1
                strMode = "MODIFY"
                If lvwdeli.SelectedItem Is Nothing Then Exit Sub
                Call doLoadrecord
                
           Case 2
                strMode = "DELETE"
                If lvwdeli.SelectedItem Is Nothing Then Exit Sub
                strMsg = MsgBox("Do You Want To Delete The Record", vbYesNo, "CSMS")
                If strMsg = vbYes Then Call doDeleterecord
                Exit Sub
                   
           Case 3
                strMode = "VIEW"
                If lvwdeli.SelectedItem Is Nothing Then Exit Sub
                Call doLoadrecord
                Call doEnable(False)
          
                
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
Dim strsql As String
strsql = "Delete from tbl_deliverables where deliverCode = '" & lvwdeli.SelectedItem.SubItems(1) & "'"
Call doSqlDelete(strsql)
Call doMsgDisplay("ASSL2026")
Call doLoadList
End Function

Private Function doLoadrecord()
    txtCode = lvwdeli.SelectedItem.SubItems(1)
    txtName = lvwdeli.SelectedItem.SubItems(2)
   ' txtParGrp = lvwdeli.SelectedItem.SubItems(3)
    'txtParGrp.Tag = lvwdeli.SelectedItem.SubItems(4)
End Function


Private Function doEnable(blnFlag As Boolean)

'    txtCode.Enabled = blnFlag
    txtName.Enabled = blnFlag
 '   txtParGrp.Enabled = blnFlag
    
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
             Call doDocgen("DELI", True)
             txtCode = udtdocInfo.docNo
             
             strsql = " Insert InTo tbl_deliverables (userid,delivercode,deliverable) values('" & udtUserInfo.userId & "','" & udtdocInfo.docRecordNo & "','" & Trim(txtName.Text) & "')"
                        
             If doSqlInsert(strsql) Then
                Call doMsgDisplay("ASSL2023")
             Else
                Call doMsgDisplay("ASSL2016")
                dodbUpdate = False
                Exit Function
             End If
             
           Case "MODIFY"
            strsql = " Update  tbl_deliverables  Set  deliverable = '" & Trim(txtName) & "' ,userid = '" & udtUserInfo.userId & "' Where delivercode  ='" & Trim(txtCode) & "'"
            
             Call doSqlUpdate(strsql)
             MsgBox "Record Updated Successfully", vbInformation, "CSMS"
             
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
    strsql = " Select deliverCode,deliverable FROM  tbl_deliverables order by deliverable"


    Call doSqlSelect(strsql, adrsRecord)
    If adrsRecord.RecordCount > 0 Then
       adrsRecord.MoveFirst
       lvwdeli.ListItems.Clear
       If adrsRecord.RecordCount > 0 Then
          adrsRecord.MoveFirst
          Do Until adrsRecord.EOF
             With lvwdeli
                  Set lstItem = .ListItems.Add(, , adrsRecord.AbsolutePosition)
                  If Not IsNull(adrsRecord("deliverCode")) Then lstItem.SubItems(1) = adrsRecord("deliverCode")
                  If Not IsNull(adrsRecord("deliverable")) Then lstItem.SubItems(2) = adrsRecord("deliverable")
                                    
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
      
    'Call frmLstVew.dolvwcommonadd(strsql, "Parent Customer List", Replace(Trim(txtParGrp), "'", "''"), blnFlag)
   ' txtParGrp = strSelName
   ' txtParGrp.Tag = strSelCode
    
End Function

Private Sub lvwdeli_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
   lvwdeli.SortKey = ColumnHeader.Index - 1
   lvwdeli.Sorted = True
End Sub

Private Sub txtName_Validate(Cancel As Boolean)
    If isExists("tbl_CustName", "T_CustName", Trim(txtName), " AND T_CustCode<> '" & Trim(txtCode) & "'", True) Then Cancel = True
End Sub

Private Sub txtParGrp_Validate(Cancel As Boolean)
    'If Trim(txtParGrp) <> "" Then Call doSelParGroup(False)
   ' If Trim(txtParGrp) = "" Then txtParGrp.Tag = ""
End Sub
