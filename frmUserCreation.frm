VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmUserCreation 
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   7170
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   11505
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
   ScaleWidth      =   11505
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame franewuser 
      BorderStyle     =   0  'None
      Height          =   2895
      Left            =   600
      TabIndex        =   8
      Top             =   2280
      Visible         =   0   'False
      Width           =   7335
      Begin VB.TextBox txtpwdRe 
         Appearance      =   0  'Flat
         Height          =   285
         IMEMode         =   3  'DISABLE
         Left            =   1800
         MaxLength       =   10
         PasswordChar    =   "*"
         TabIndex        =   15
         Tag             =   "Confirm Password"
         Top             =   1780
         Width           =   2115
      End
      Begin VB.TextBox txtpwd 
         Appearance      =   0  'Flat
         Height          =   285
         IMEMode         =   3  'DISABLE
         Left            =   1800
         MaxLength       =   10
         PasswordChar    =   "*"
         TabIndex        =   14
         Tag             =   "Password"
         Top             =   1400
         Width           =   2115
      End
      Begin VB.TextBox txtuserid 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1800
         MaxLength       =   10
         TabIndex        =   13
         Tag             =   "User ID"
         ToolTipText     =   "Maximum Length is 10"
         Top             =   1000
         Width           =   2115
      End
      Begin VB.CommandButton cmdok 
         Caption         =   "Ok"
         Height          =   315
         Left            =   4920
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   2280
         Width           =   975
      End
      Begin VB.CommandButton cmdcancel 
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   315
         Left            =   6000
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   2280
         Width           =   975
      End
      Begin VB.TextBox txtUserName 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1800
         MaxLength       =   20
         TabIndex        =   10
         Tag             =   "User Name"
         ToolTipText     =   "Maximum Length is 20"
         Top             =   600
         Width           =   2115
      End
      Begin VB.ListBox lstModule 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1500
         Left            =   4920
         Style           =   1  'Checkbox
         TabIndex        =   9
         Tag             =   "Default Menu"
         Top             =   600
         Width           =   2175
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   18
         Left            =   1440
         TabIndex        =   27
         Top             =   1825
         Width           =   105
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   17
         Left            =   1440
         TabIndex        =   26
         Top             =   645
         Width           =   105
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   16
         Left            =   1440
         TabIndex        =   25
         Top             =   1045
         Width           =   105
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   15
         Left            =   1440
         TabIndex        =   24
         Top             =   1445
         Width           =   105
      End
      Begin VB.Label lblReq 
         AutoSize        =   -1  'True
         Caption         =   "Required"
         Height          =   195
         Index           =   4
         Left            =   480
         TabIndex        =   23
         Top             =   2280
         Width           =   765
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   4
         Left            =   240
         TabIndex        =   22
         Top             =   2280
         Width           =   105
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Confirm Password"
         Height          =   480
         Index           =   8
         Left            =   240
         TabIndex        =   21
         Top             =   1682
         Width           =   945
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Password"
         Height          =   195
         Index           =   7
         Left            =   240
         TabIndex        =   20
         Top             =   1445
         Width           =   810
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "User Name"
         Height          =   195
         Index           =   6
         Left            =   240
         TabIndex        =   19
         Top             =   645
         Width           =   945
      End
      Begin VB.Label lbluserId 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "User ID"
         Height          =   195
         Left            =   240
         TabIndex        =   18
         Top             =   1045
         Width           =   660
      End
      Begin VB.Label lblTitle 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "USER CREATION"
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
         Height          =   240
         Left            =   2280
         TabIndex        =   17
         Top             =   240
         Width           =   1710
      End
      Begin VB.Shape Shape1 
         Height          =   2655
         Left            =   120
         Top             =   120
         Width           =   7095
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Modules"
         Height          =   195
         Index           =   15
         Left            =   4080
         TabIndex        =   16
         Top             =   645
         Width           =   690
      End
   End
   Begin VB.Frame fraUser 
      BorderStyle     =   0  'None
      Height          =   6975
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10335
      Begin VB.CommandButton cmdAction 
         Caption         =   "Close"
         Height          =   265
         Index           =   4
         Left            =   7305
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   480
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "UnBlock Id"
         Height          =   265
         Index           =   3
         Left            =   5460
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   480
         Width           =   1300
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Block Id"
         Height          =   265
         Index           =   2
         Left            =   3615
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   480
         Width           =   1300
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "New UserId"
         Height          =   265
         Index           =   0
         Left            =   145
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   480
         Width           =   1300
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Modify"
         Height          =   265
         Index           =   1
         Left            =   1984
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   480
         Width           =   1300
      End
      Begin MSComctlLib.ListView lvwUser 
         Height          =   6015
         Left            =   120
         TabIndex        =   7
         Top             =   960
         Width           =   8295
         _ExtentX        =   14631
         _ExtentY        =   10610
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
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   6
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Text            =   "Sr.No"
            Object.Width           =   1235
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "User ID"
            Object.Width           =   3528
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "User Name"
            Object.Width           =   4234
         EndProperty
         BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   3
            Text            =   "Created On"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   4
            Text            =   "Pwd"
            Object.Width           =   0
         EndProperty
         BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   5
            Text            =   "Acceslvl"
            Object.Width           =   0
         EndProperty
      End
      Begin VB.Label lblFormHeading 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "USER ADMINISTRATION"
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   0
         TabIndex        =   6
         Top             =   0
         Width           =   10080
      End
   End
End
Attribute VB_Name = "frmUserCreation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Program for AMC Form
'Programmer    :    Joseph John
'Date Created  :    03-Jan-2003

Option Explicit

Dim strMode As String
Dim strArrCtrl() As String

Private Sub cmdAction_Click(Index As Integer)
    Call doClear(Me)
    Call doClearListBox
    Call doEnable(True)
    Select Case Index
           Case 0
                strMode = "USER CREATION"
                
           Case 1
                strMode = "MODIFY"
                If lvwUser.SelectedItem Is Nothing Then Exit Sub
                Call doLoadrecord
                Call doEnable(False)
                TXTPWD.Enabled = True
                txtpwdRe.Enabled = True
                If lvwUser.SelectedItem.SubItems(1) <> "Admin" Then lstModule.Enabled = True
                
           Case 2
                strMode = "BLOCK USER"
                If lvwUser.SelectedItem Is Nothing Then Exit Sub
                If lvwUser.SelectedItem.SubItems(1) = "Admin" Then
                   Call doMsgDisplay("ASSL4002", "Admin Cannot Be Blocked")
                   Exit Sub
                End If
                If lvwUser.SelectedItem.SubItems(1) = udtUserInfo.userId Then
                   Call doMsgDisplay("ASSL4002", "Logged User Cannot Be Blocked")
                   Exit Sub
                End If
                
                Call doLoadrecord
                Call doEnable(False)
           
           Case 3
                strMode = "UNBLOCK USER"
                Call doEnable(False)
                txtuserid.Enabled = True
                                
           Case 4
                Unload Me
                Exit Sub
    End Select
    lblTitle.Caption = strMode
    franewuser.Visible = True
    Call doLockfrm(Me)
    franewuser.Enabled = True
    If txtUserName.Enabled = True And strMode = "USER CREATION" Then txtUserName.SetFocus
    If TXTPWD.Enabled = True And strMode = "MODIFY" Then TXTPWD.SetFocus
    If txtuserid.Enabled = True And strMode = "UNBLOCK USER" Then txtuserid.SetFocus
        
End Sub

Private Function doClearListBox()
    lstModule.Selected(0) = 0
    lstModule.Selected(1) = 0
    lstModule.Selected(2) = 0
    lstModule.Selected(3) = 0
    lstModule.Selected(4) = 0
    lstModule.Selected(5) = 0
End Function

Private Function doEnable(blnFlag As Boolean)
    txtUserName.Enabled = blnFlag
    txtuserid.Enabled = blnFlag
    TXTPWD.Enabled = blnFlag
    txtpwdRe.Enabled = blnFlag
    lstModule.Enabled = blnFlag
End Function

Private Function doLoadrecord()
    txtUserName = lvwUser.SelectedItem.SubItems(2)
    txtuserid = lvwUser.SelectedItem.SubItems(1)
    TXTPWD = lvwUser.SelectedItem.SubItems(4)
    txtpwdRe = lvwUser.SelectedItem.SubItems(4)
    lstModule.Selected(0) = Mid(lvwUser.SelectedItem.SubItems(5), 1, 1)
    lstModule.Selected(1) = Mid(lvwUser.SelectedItem.SubItems(5), 2, 1)
    lstModule.Selected(2) = Mid(lvwUser.SelectedItem.SubItems(5), 3, 1)
    lstModule.Selected(3) = Mid(lvwUser.SelectedItem.SubItems(5), 4, 1)
    lstModule.Selected(4) = Mid(lvwUser.SelectedItem.SubItems(5), 5, 1)
    lstModule.Selected(5) = Mid(lvwUser.SelectedItem.SubItems(5), 6, 1)
    
End Function

Private Sub cmdCancel_Click()
    franewuser.Visible = False
    Call doUnlockfrm(Me)
End Sub

Private Sub cmdok_Click()
Dim iLoop As Integer
    If getformValidate(Me, txtUserName, txtuserid, TXTPWD, txtpwdRe) = False Then Exit Sub
    
    If Trim(TXTPWD) <> Trim(txtpwdRe) Then
       Call doMsgDisplay("ASSL2012")
       If txtpwdRe.Enabled = True Then txtpwdRe.SetFocus
       Exit Sub
    End If
    
    For iLoop = 0 To 5
        If lstModule.Selected(iLoop) = True Then GoTo 100
    Next iLoop
    Call doMsgDisplay("ASSL2010", "Access Level")
    Exit Sub
    
100:
    Call dodbUpdate
'    franewuser.Visible = False
End Sub

Private Function dodbUpdate()
Dim strsql As String
Dim iLoop As Integer
Dim strAccess As String

For iLoop = 0 To 5
    If lstModule.Selected(iLoop) = True Then
       strAccess = strAccess & 1
    Else
       strAccess = strAccess & 0
    End If
Next iLoop
strAccess = Trim(strAccess)

On Error GoTo ERR_HANDLER
adcnDb.BeginTrans
    
    If strMode = "USER CREATION" Then
       strsql = " Insert InTo tbl_User (T_UserName,T_Userid,T_PassWord,T_Access,D_Createddate," & _
                " T_Activestatus,T_usercontrolid,D_updateddate) VALUES ('" & Trim(txtUserName) & "'," & _
                " '" & Trim(txtuserid) & "','" & Trim(TXTPWD) & "','" & strAccess & "'," & _
                " " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " ," & _
                " '0','" & udtUserInfo.userId & "'," & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " )"
        
       If doSqlInsert(strsql) = False Then GoTo ERR_HANDLER
          
       adcnDb.CommitTrans
       Call doLoadUser
       Call doMsgDisplay("ASSL2015", "Inserted")
       franewuser.Visible = False
       Call doUnlockfrm(Me)
       Exit Function
       
    ElseIf strMode = "MODIFY" Then
       strsql = " Update tbl_User  set T_PassWord ='" & Trim(TXTPWD) & "'," & _
                " D_updateddate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & ", " & _
                " T_Access ='" & strAccess & "' where  T_Userid = '" & Trim(txtuserid) & "'"
        
       If doSqlUpdate(strsql) = False Then GoTo ERR_HANDLER
          
       adcnDb.CommitTrans
       Call doLoadUser
       Call doUserchk
       Call doMsgDisplay("ASSL2015", "Updated")
       franewuser.Visible = False
       Call doUnlockfrm(Me)
       Exit Function
       
    ElseIf strMode = "BLOCK USER" Then
        strsql = " Update tbl_User  set T_Activestatus ='1'," & _
                " D_updateddate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " " & _
                " where  T_Userid = '" & Trim(txtuserid) & "'"
        
       If doSqlUpdate(strsql) = False Then GoTo ERR_HANDLER
          
       adcnDb.CommitTrans
       Call doLoadUser
       Call doMsgDisplay("ASSL9999", "User Is Removed from The List")
       franewuser.Visible = False
       Call doUnlockfrm(Me)
       Exit Function
    
    ElseIf strMode = "UNBLOCK USER" Then
       strsql = " Update tbl_User  set T_Activestatus ='0'," & _
                " D_updateddate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " " & _
                " where  T_Userid = '" & Trim(txtuserid) & "'"
        
       If doSqlUpdate(strsql) = False Then GoTo ERR_HANDLER
          
       adcnDb.CommitTrans
       Call doLoadUser
       Call doMsgDisplay("ASSL9999", "User Became Active")
       franewuser.Visible = False
       Call doUnlockfrm(Me)
       Exit Function
    End If
    
ERR_HANDLER:
    adcnDb.RollbackTrans
    Call doMsgDisplay("ASSL2016")
    
End Function

Private Function doUserchk()
Dim adrsUser As New ADODB.Recordset
Dim strAccess As String
Dim strsql As String
   
   strsql = " Select T_Access from tbl_User Where T_Userid ='" & udtUserInfo.userId & "'"
   Call doSqlSelect(strsql, adrsUser)
   If adrsUser.RecordCount > 0 Then
      If adrsUser("T_Access") <> "" Then strAccess = adrsUser("T_Access")
      If Mid(strAccess, 1, 1) = 1 Then mdifrmCSMS.lstMaster.Enabled = True Else mdifrmCSMS.lstMaster.Enabled = False
      If Mid(strAccess, 2, 1) = 1 Then mdifrmCSMS.lstContract.Enabled = True Else mdifrmCSMS.lstContract.Enabled = False
      If Mid(strAccess, 3, 1) = 1 Then mdifrmCSMS.lstCall.Enabled = True Else mdifrmCSMS.lstCall.Enabled = False
      If Mid(strAccess, 4, 1) = 1 Then mdifrmCSMS.lstInventory.Enabled = True Else mdifrmCSMS.lstInventory.Enabled = False
      If Mid(strAccess, 5, 1) = 1 Then mdifrmCSMS.lstBilling.Enabled = True Else mdifrmCSMS.lstBilling.Enabled = False
      If Mid(strAccess, 6, 1) = 1 Then mdifrmCSMS.lstAdmin.Enabled = True Else mdifrmCSMS.lstAdmin.Enabled = False
   End If
Set adrsUser = Nothing
End Function


Private Sub Form_Load()
    Call doFormSettings(Me)
    Call doLoadUser
    Call doloadmodule
End Sub

Private Function doLoadUser()
Dim adrsUser As New ADODB.Recordset
Dim lstItem As ListItem
Dim strsql As String
    strsql = " Select T_UserName,T_Userid,T_PassWord,T_Access,D_Createddate From " & _
             " tbl_User  Where T_Activestatus ='0' order by T_UserName "
    Call doSqlSelect(strsql, adrsUser)
    lvwUser.ListItems.Clear
    If adrsUser.RecordCount > 0 Then
       adrsUser.MoveFirst
       Do Until adrsUser.EOF
          With lvwUser
               Set lstItem = .ListItems.Add(, , adrsUser.AbsolutePosition)
               If Not IsNull(adrsUser("T_Userid")) Then lstItem.SubItems(1) = adrsUser("T_Userid")
               If Not IsNull(adrsUser("T_UserName")) Then lstItem.SubItems(2) = adrsUser("T_UserName")
               If Not IsNull(adrsUser("D_Createddate")) Then lstItem.SubItems(3) = Format(adrsUser("D_Createddate"), "dd/MMM/yyyy")
               If Not IsNull(adrsUser("T_PassWord")) Then lstItem.SubItems(4) = adrsUser("T_PassWord")
               If Not IsNull(adrsUser("T_Access")) Then lstItem.SubItems(5) = adrsUser("T_Access")
               adrsUser.MoveNext
               
          End With
       Loop
    End If
End Function

Private Function doloadmodule()

    lstModule.Clear
    lstModule.AddItem "Master"
    lstModule.ListIndex = 0
    
    lstModule.AddItem "M/C Database"
    lstModule.ListIndex = 1
    
    lstModule.AddItem "Call Hadling"
    lstModule.ListIndex = 2
    
    lstModule.AddItem "Inventory"
    lstModule.ListIndex = 3
    
    lstModule.AddItem "Billing"
    lstModule.ListIndex = 4
    
    lstModule.AddItem "Admin"
    lstModule.ListIndex = 5
           
End Function

Private Sub lvwUser_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
   lvwUser.SortKey = ColumnHeader.Index - 1
   lvwUser.Sorted = True
End Sub

Private Sub txtpwd_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtpwdRe_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtuserid_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtuserid_LostFocus()
Dim adrsUser As New ADODB.Recordset
Dim strsql As String

    If Trim(txtuserid) <> "" Then
        If strMode = "USER CREATION" Then
           If isExists("tbl_user", "T_Userid", Trim(txtuserid), , True) Then
              If txtuserid.Enabled = True Then txtuserid.SetFocus
           End If
        ElseIf strMode = "UNBLOCK USER" Then
           strsql = " Select T_UserName,T_Userid,T_PassWord,T_Access,D_Createddate,T_Activestatus From " & _
                    " tbl_User  Where T_Userid ='" & Trim(txtuserid) & "'"
           Call doSqlSelect(strsql, adrsUser)
           If adrsUser.RecordCount > 0 Then
              If adrsUser("T_Activestatus") = "0" Then
                 Call doMsgDisplay("ASSL4002", "The User Is Active")
                 If txtuserid.Enabled = True Then txtuserid.SetFocus
                 Exit Sub
              Else
                 If adrsUser("T_UserName") <> "" Then txtUserName = adrsUser("T_UserName")
                 If adrsUser("T_Userid") <> "" Then txtuserid = adrsUser("T_Userid")
                 If adrsUser("T_PassWord") <> "" Then TXTPWD = adrsUser("T_PassWord")
                 If adrsUser("T_PassWord") <> "" Then txtpwdRe = adrsUser("T_PassWord")
                 If adrsUser("T_Access") <> "" Then lstModule.Selected(0) = Mid(adrsUser("T_Access"), 1, 1)
                 If adrsUser("T_Access") <> "" Then lstModule.Selected(1) = Mid(adrsUser("T_Access"), 2, 1)
                 If adrsUser("T_Access") <> "" Then lstModule.Selected(2) = Mid(adrsUser("T_Access"), 3, 1)
                 If adrsUser("T_Access") <> "" Then lstModule.Selected(3) = Mid(adrsUser("T_Access"), 4, 1)
                 If adrsUser("T_Access") <> "" Then lstModule.Selected(4) = Mid(adrsUser("T_Access"), 5, 1)
                 If adrsUser("T_Access") <> "" Then lstModule.Selected(5) = Mid(adrsUser("T_Access"), 6, 1)
              End If
           Else
              Call doMsgDisplay("ASSL9999", "Invalid User Name")
              If txtuserid.Enabled = True Then txtuserid.SetFocus
              Exit Sub
           End If
        End If
    End If
End Sub

Private Sub txtUserName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub
