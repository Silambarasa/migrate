VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmCstDept 
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   7170
   ClientLeft      =   15
   ClientTop       =   15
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
   ScaleHeight     =   7170
   ScaleWidth      =   11970
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraCustomerGrp 
      BorderStyle     =   0  'None
      Height          =   2415
      Left            =   240
      TabIndex        =   13
      Top             =   2400
      Visible         =   0   'False
      Width           =   6255
      Begin VB.TextBox txtLocation 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   30
         TabIndex        =   21
         Tag             =   "Location Name"
         Top             =   1320
         Width           =   3015
      End
      Begin VB.TextBox txtCode 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         MaxLength       =   5
         TabIndex        =   7
         Tag             =   "Department Code"
         Top             =   600
         Width           =   615
      End
      Begin VB.CommandButton cmdOk 
         Caption         =   "Ok"
         Height          =   315
         Left            =   3840
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   1680
         Width           =   975
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   315
         Left            =   4920
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   1680
         Width           =   975
      End
      Begin VB.TextBox txtCstGrp 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   200
         TabIndex        =   8
         Tag             =   "Customer Department Name"
         Top             =   960
         Width           =   3255
      End
      Begin VB.Image imgHelpLoc 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   5160
         Stretch         =   -1  'True
         Top             =   1320
         Width           =   255
      End
      Begin VB.Label lbllocation 
         AutoSize        =   -1  'True
         Caption         =   "Location"
         ForeColor       =   &H00404040&
         Height          =   195
         Left            =   960
         TabIndex        =   23
         Top             =   1440
         Width           =   705
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   1
         Left            =   1920
         TabIndex        =   22
         Top             =   1440
         Width           =   105
      End
      Begin VB.Shape Shape3 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   2055
         Left            =   120
         Top             =   120
         Width           =   6015
      End
      Begin VB.Label lblCode 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Code"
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
         Left            =   360
         TabIndex        =   19
         Top             =   615
         Width           =   495
      End
      Begin VB.Label lblTitleCity 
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
         TabIndex        =   18
         Top             =   240
         Width           =   855
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   3
         Left            =   360
         TabIndex        =   17
         Top             =   1740
         Width           =   105
      End
      Begin VB.Label lblReq 
         AutoSize        =   -1  'True
         Caption         =   "Required"
         Height          =   195
         Index           =   3
         Left            =   480
         TabIndex        =   16
         Top             =   1740
         Width           =   765
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   1920
         TabIndex        =   15
         Top             =   960
         Width           =   105
      End
      Begin VB.Label lblCstGrp 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Customer Dept."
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
         Left            =   360
         TabIndex        =   14
         Top             =   975
         Width           =   1545
      End
   End
   Begin VB.Frame fraPanel 
      BorderStyle     =   0  'None
      Height          =   6855
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11895
      Begin VB.CommandButton cmdAction 
         Caption         =   "View"
         Height          =   255
         Index           =   3
         Left            =   3627
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   360
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Close"
         Height          =   255
         Index           =   5
         Left            =   6045
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   360
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Print"
         Enabled         =   0   'False
         Height          =   255
         Index           =   4
         Left            =   4836
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   360
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Delete"
         Enabled         =   0   'False
         Height          =   255
         Index           =   2
         Left            =   2418
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   360
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Modify"
         Height          =   255
         Index           =   1
         Left            =   1209
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   360
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Insert"
         Height          =   255
         Index           =   0
         Left            =   0
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   360
         Width           =   1000
      End
      Begin MSComctlLib.ListView lvwCstGroup 
         Height          =   6135
         Left            =   0
         TabIndex        =   11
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
            Object.Width           =   1764
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "Code"
            Object.Width           =   1764
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "Customer Department"
            Object.Width           =   7937
         EndProperty
         BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   3
            Text            =   "Location"
            Object.Width           =   4410
         EndProperty
         BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   4
            Text            =   "SourceID"
            Object.Width           =   0
         EndProperty
      End
      Begin MSComctlLib.ListView lstCommon 
         Height          =   6135
         Left            =   8760
         TabIndex        =   20
         Top             =   720
         Visible         =   0   'False
         Width           =   3015
         _ExtentX        =   5318
         _ExtentY        =   10821
         View            =   3
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   16777215
         BorderStyle     =   1
         Appearance      =   0
         NumItems        =   1
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Text            =   "DEPARTMENT LIST"
            Object.Width           =   7585
         EndProperty
      End
      Begin VB.Label lblFormHeading 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "CUSTOMER DEPARTMENT/BRANCH MASTER"
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   0
         TabIndex        =   12
         Top             =   0
         Width           =   11835
      End
   End
End
Attribute VB_Name = "frmCstDept"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Program for Cutomer Department Form
'Date Created  :    04-Dec-2002
'Programmer    :    Joseph John

Option Explicit
Dim strMode As String

Private Sub cmdAction_Click(Index As Integer)
Call doEnable(True)
Call doClear(Me)

    Select Case Index
           Case 0
                strMode = "INSERT"
                lstCommon.Visible = True
                
           Case 1
                strMode = "MODIFY"
                If lvwCstGroup.SelectedItem Is Nothing Then Exit Sub
                Call doLoadrecord
                lstCommon.Visible = True
                
           Case 2
                strMode = "DELETE"
                
           Case 3
                strMode = "VIEW"
                If lvwCstGroup.SelectedItem Is Nothing Then Exit Sub
                Call doLoadrecord
                Call doEnable(False)
                
           Case 4
                strMode = "PRINT"
                
           Case 5
                Unload Me
                Exit Sub
     End Select
     
fraCustomerGrp.Visible = True
Call doLockfrm(Me)

fraCustomerGrp.Enabled = True
End Sub

Private Function doLoadrecord()
    txtCode = lvwCstGroup.SelectedItem.SubItems(1)
    txtCstGrp = lvwCstGroup.SelectedItem.SubItems(2)
    txtLocation = lvwCstGroup.SelectedItem.SubItems(3)
    lbllocation.Tag = lvwCstGroup.SelectedItem.SubItems(4)
End Function

Private Function doEnable(blnFlag As Boolean)
'    txtCode.Enabled = blnFlag
    txtCstGrp.Enabled = blnFlag
    txtLocation.Enabled = blnFlag
    imgHelpLoc.Enabled = blnFlag
End Function

Private Sub cmdCancel_Click()
    fraCustomerGrp.Visible = False
    lstCommon.Visible = False
    Call doUnlockfrm(frmCstDept)
End Sub

Private Sub cmdok_Click()
    If getformValidate(Me, txtCstGrp) = False Then Exit Sub
    
    If strMode = "VIEW" Then
       Call doUnlockfrm(Me)
       fraCustomerGrp.Visible = False
       Exit Sub
    End If
    
    If dodbUpdate Then
       Call doLoadList
       Call doUnlockfrm(Me)
       fraCustomerGrp.Visible = False
       lstCommon.Visible = False
    End If
    
End Sub

Private Function dodbUpdate() As Boolean
Dim strCode As String
Dim strsql As String

    Select Case strMode
           Case "INSERT"
                Call doDocgen("DEPT", True)
                strCode = udtdocInfo.docNo
                strsql = " Insert InTo tbl_CustDept (userid,n_recordid,T_DeptCode,T_DeptName, " & _
                         " T_sourceid,D_updateddate,T_usercontrolid, T_ActiveStatus) VALUES ( '" & udtUserInfo.userId & "'," & udtdocInfo.docRecordNo & "," & _
                         " '" & strCode & "','" & Trim(txtCstGrp) & "','" & lbllocation.Tag & "'," & _
                         " " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " ," & _
                         " '" & udtUserInfo.userId & "', '0')"
                        
                If doSqlInsert(strsql) Then
                   Call doMsgDisplay("ASSL2023")
                   dodbUpdate = True
                Else
                   Call doMsgDisplay("ASSL2016")
                   dodbUpdate = False
                End If
           Case "MODIFY"
                strCode = lvwCstGroup.SelectedItem.SubItems(1)
                
                strsql = " Update tbl_CustDept SET T_DeptName='" & Trim(txtCstGrp) & "', " & _
                    " userid = '" & udtUserInfo.userId & "'," & _
                         " D_updateddate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " ," & _
                         " T_usercontrolid ='" & udtUserInfo.userId & "',T_sourceid = '" & lbllocation.Tag & "' WHERE T_DeptCode ='" & strCode & "'"
                If doSqlUpdate(strsql) Then
                   Call doMsgDisplay("ASSL2024")
                   dodbUpdate = True
                Else
                   Call doMsgDisplay("ASSL2016")
                   dodbUpdate = False
                End If
           
    End Select
    
End Function


Private Sub Form_Load()
    Call doFormSettings(Me)
    Call doLoadList
End Sub

Private Function doLoadList()
Dim adrsRecord As New ADODB.Recordset
Dim lstItem  As ListItem
Dim strsql As String
    strsql = " Select b.t_aname,a.T_sourceid,a.T_DeptCode,a.T_DeptName FROM tbl_CustDept as a,tbl_area as b where a.T_sourceid =b.T_sourceid "

    Call doSqlSelect(strsql, adrsRecord)
    If adrsRecord.RecordCount > 0 Then
       adrsRecord.MoveFirst
       lvwCstGroup.ListItems.Clear
       If adrsRecord.RecordCount > 0 Then
          adrsRecord.MoveFirst
          Do Until adrsRecord.EOF
             With lvwCstGroup
                  Set lstItem = .ListItems.Add(, , adrsRecord.AbsolutePosition)
                  If Not IsNull(adrsRecord("T_DeptCode")) Then lstItem.SubItems(1) = adrsRecord("T_DeptCode")
                  If Not IsNull(adrsRecord("T_DeptName")) Then lstItem.SubItems(2) = adrsRecord("T_DeptName")
                  If Not IsNull(adrsRecord("T_Aname")) Then lstItem.SubItems(3) = adrsRecord("T_Aname")
                  If Not IsNull(adrsRecord("T_sourceid")) Then lstItem.SubItems(4) = adrsRecord("T_sourceid")
             End With
             adrsRecord.MoveNext
          Loop
       End If
    End If
    
Set adrsRecord = Nothing
Set lstItem = Nothing
End Function

Private Sub ImgHelpLoc_Click()
Call doSellocation(True)
    'txtName = ""
    'lblName.Tag = ""
End Sub

Private Sub lvwCstGroup_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
   ' When a ColumnHeader object is clicked, the ListView control is
   ' sorted by the subitems of that column.
   ' Set the SortKey to the Index of the ColumnHeader - 1
   lvwCstGroup.SortKey = ColumnHeader.Index - 1
   ' Set Sorted to True to sort the list.
   lvwCstGroup.Sorted = True
End Sub

Private Sub lvwCstGroup_DblClick()
    Call cmdAction_Click(3)
End Sub

Private Sub txtCode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCstGrp_Change()
    doLoadFilterDept
End Sub

Private Sub txtCstGrp_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Function doLoadFilterDept()
Dim adrsRecord As New ADODB.Recordset
Dim lstItem  As ListItem
Dim strsql As String
    strsql = " Select T_DeptCode,T_DeptName FROM tbl_CustDept  Where T_DeptName Like '" & txtCstGrp & "%'"

    Call doSqlSelect(strsql, adrsRecord)
    lstCommon.ListItems.Clear
    If adrsRecord.RecordCount > 0 Then
       adrsRecord.MoveFirst
       Do Until adrsRecord.EOF
          Set lstItem = lstCommon.ListItems.Add(, "KEY" & adrsRecord("T_DeptCode"), adrsRecord("T_DeptName"))
          adrsRecord.MoveNext
       Loop
    End If
    
Set adrsRecord = Nothing
Set lstItem = Nothing
End Function


Private Sub txtCstGrp_Validate(Cancel As Boolean)
    If isExists("tbl_CustDept", "T_DeptName", Trim(txtCstGrp), " AND T_DeptCode<> '" & Trim(txtCode) & "'", True) Then Cancel = True
End Sub
Private Function doSellocation(blnFlag As Boolean)
Dim strsql As String
    strsql = " Select T_AName,T_sourceid FROM tbl_Area Order By T_AName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Location List", Replace(Trim(txtLocation), "'", "''"), blnFlag)
    txtLocation = strSelName
    lbllocation.Tag = strSelCode
        
End Function
