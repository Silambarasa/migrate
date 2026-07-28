VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmAreaManager 
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   6960
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   7170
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
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6960
   ScaleWidth      =   7170
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraManager 
      BorderStyle     =   0  'None
      Height          =   2415
      Left            =   360
      TabIndex        =   12
      Top             =   2400
      Visible         =   0   'False
      Width           =   6255
      Begin VB.TextBox txtName 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   30
         TabIndex        =   8
         Tag             =   "Manager Name"
         Top             =   1200
         Width           =   3255
      End
      Begin VB.TextBox txtCode 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         Locked          =   -1  'True
         MaxLength       =   30
         TabIndex        =   7
         Tag             =   "Country Name"
         Top             =   720
         Width           =   495
      End
      Begin VB.CommandButton cmdOk 
         Caption         =   "Ok"
         Height          =   315
         Left            =   3840
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   1800
         Width           =   975
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   315
         Left            =   4920
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   1800
         Width           =   975
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   12
         Left            =   1920
         TabIndex        =   18
         Top             =   1200
         Width           =   105
      End
      Begin VB.Label lblName 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Manager Name"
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
         TabIndex        =   17
         Top             =   1222
         Width           =   1455
      End
      Begin VB.Shape Shape3 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   2175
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
         TabIndex        =   16
         Top             =   742
         Width           =   495
      End
      Begin VB.Label lblTitleManager 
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
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   3
         Left            =   360
         TabIndex        =   14
         Top             =   1920
         Width           =   105
      End
      Begin VB.Label lblReq 
         AutoSize        =   -1  'True
         Caption         =   "Required"
         Height          =   195
         Index           =   3
         Left            =   480
         TabIndex        =   13
         Top             =   1920
         Width           =   765
      End
   End
   Begin VB.Frame fraPanel 
      BorderStyle     =   0  'None
      Height          =   6855
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7215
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
         Caption         =   "Delete"
         Height          =   255
         Index           =   2
         Left            =   2418
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   360
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Print"
         Height          =   255
         Index           =   4
         Left            =   4836
         Style           =   1  'Graphical
         TabIndex        =   5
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
         Caption         =   "View"
         Height          =   255
         Index           =   3
         Left            =   3627
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   360
         Width           =   1000
      End
      Begin MSComctlLib.ListView lvwManager 
         Height          =   6135
         Left            =   0
         TabIndex        =   19
         Top             =   720
         Width           =   7095
         _ExtentX        =   12515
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
            Object.Width           =   1764
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "Code"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "Name"
            Object.Width           =   7937
         EndProperty
      End
      Begin VB.Label lblFormHeading 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "AREA MANAGER MASTER"
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   0
         TabIndex        =   11
         Top             =   0
         Width           =   7155
      End
   End
End
Attribute VB_Name = "frmAreaManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Program for Area Manager Form
'Date Created  :    03-Dec-2002
'Programmer    :    Joseph John

Option Explicit
Dim strMode As String

Private Sub cmdAction_Click(Index As Integer)
Call doEnable(True)
Call doClear(Me)
     Select Case Index
           Case 0
                strMode = "INSERT"
                
           Case 1
                strMode = "MODIFY"
                If lvwManager.SelectedItem Is Nothing Then Exit Sub
                Call doLoadrecord
                
           Case 2
                strMode = "DELETE"
                If lvwManager.SelectedItem Is Nothing Then Exit Sub
                Call doLoadrecord
                Call doEnable(False)
                
           Case 3
                strMode = "VIEW"
                If lvwManager.SelectedItem Is Nothing Then Exit Sub
                Call doLoadrecord
                Call doEnable(False)
                
           Case 4
                strMode = "PRINT"
                Call doPrintAreaManager
                Exit Sub
                
           Case 5
                Unload Me
                Exit Sub
     End Select
     
fraManager.Visible = True
Call doLockfrm(Me)

lblTitleManager.Caption = strMode
fraManager.Enabled = True
End Sub
'
'Private Function doprint()
'Dim Report As New rptAreaManager
'Dim frmViewer As New frmReport
'Dim adrsArea As New ADODB.Recordset
'Dim strsql As String
'
'    strsql = " Select T_AmCode,T_AmName FROM tbl_Area_Manager "
'    Call doSqlSelect(strsql, adrsArea)
'
'    If adrsArea.RecordCount > 0 Then
'       Report.Database.Tables(1).SetDataSource adrsArea
'       frmViewer.CRCommonViewer.ReportSource = Report
'       Screen.MousePointer = vbHourglass
'       frmViewer.CRCommonViewer.ViewReport
'       Call dofrmPosition(frmViewer)
'       Screen.MousePointer = vbDefault
'    Else
'       mdifrmCSMS.staCsms.Panels(1).Text = doMsgDisplay("ASSL2007")
'    End If
'
'Set adrsArea = Nothing
'End Function

Private Function doEnable(blnFlag As Boolean)
'    txtCode.Enabled = blnFlag
    txtName.Enabled = blnFlag
End Function

Private Function doLoadrecord()
    txtCode = lvwManager.SelectedItem.SubItems(1)
    txtName = lvwManager.SelectedItem.SubItems(2)
End Function

Private Sub cmdCancel_Click()
    fraManager.Visible = False
    Call doUnlockfrm(Me)
End Sub

Private Sub cmdok_Click()
    If getformValidate(Me, txtName) = False Then Exit Sub
    
    If strMode = "VIEW" Then
       Call doUnlockfrm(Me)
       fraManager.Visible = False
       Exit Sub
    End If
    
    If dodbUpdate Then
       Call doLoadList
       Call doUnlockfrm(Me)
       fraManager.Visible = False
    End If
    
End Sub

Private Function dodbUpdate() As Boolean
Dim strCode As String
Dim strsql As String

    Select Case strMode
           Case "INSERT"
                Call doDocgen("AM", True)
                strCode = udtdocInfo.docNo
                strsql = " Insert InTo tbl_Area_Manager (n_recordid,T_AmCode,T_AmName, " & _
                         " T_sourceid,D_updateddate,T_usercontrolid,T_Activestatus) VALUES ( " & udtdocInfo.docRecordNo & "," & _
                         " '" & strCode & "','" & Trim(txtName) & "','" & udtsourceInfo.strSourceID & "'," & _
                         " " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " ," & _
                         " '" & udtUserInfo.userId & "','0')"
                        
                If doSqlInsert(strsql) Then
                   Call doMsgDisplay("ASSL2023")
                   dodbUpdate = True
                Else
                   Call doMsgDisplay("ASSL2016")
                   dodbUpdate = False
                End If
           Case "MODIFY"
                strCode = lvwManager.SelectedItem.SubItems(1)
                
                strsql = " Update tbl_Area_Manager SET T_AmName='" & Trim(txtName) & "', " & _
                         " D_updateddate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " ," & _
                         " T_usercontrolid ='" & udtUserInfo.userId & "' WHERE T_AmCode ='" & strCode & "'"
                
                If doSqlUpdate(strsql) Then
                   Call doMsgDisplay("ASSL2024")
                   dodbUpdate = True
                Else
                   Call doMsgDisplay("ASSL2016")
                   dodbUpdate = False
                End If
            Case "DELETE"
                strCode = lvwManager.SelectedItem.SubItems(1)
                
                strsql = " Update tbl_Area_Manager SET T_Activestatus='1', " & _
                         " D_updateddate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " ," & _
                         " T_usercontrolid ='" & udtUserInfo.userId & "' WHERE T_AmCode ='" & strCode & "'"
                         
                If doSqlUpdate(strsql) Then
                   Call doMsgDisplay("ASSL2026")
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
    strsql = " Select T_AmCode,T_AmName FROM tbl_Area_Manager Where T_Activestatus ='0' "
    Call doSqlSelect(strsql, adrsRecord)
    If adrsRecord.RecordCount > 0 Then
       adrsRecord.MoveFirst
       lvwManager.ListItems.Clear
       If adrsRecord.RecordCount > 0 Then
          adrsRecord.MoveFirst
          Do Until adrsRecord.EOF
             With lvwManager
                  Set lstItem = .ListItems.Add(, , adrsRecord.AbsolutePosition)
                  If Not IsNull(adrsRecord("T_AmCode")) Then lstItem.SubItems(1) = adrsRecord("T_AmCode")
                  If Not IsNull(adrsRecord("T_AmName")) Then lstItem.SubItems(2) = adrsRecord("T_AmName")
             End With
             adrsRecord.MoveNext
          Loop
       End If
    End If
    
Set adrsRecord = Nothing
Set lstItem = Nothing
End Function

Private Sub lvwManager_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
   ' When a ColumnHeader object is clicked, the ListView control is
   ' sorted by the subitems of that column.
   ' Set the SortKey to the Index of the ColumnHeader - 1
   lvwManager.SortKey = ColumnHeader.Index - 1
   ' Set Sorted to True to sort the list.
   lvwManager.Sorted = True
End Sub

Private Sub lvwManager_DblClick()
    Call cmdAction_Click(3)
End Sub

Private Sub txtName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtName_Validate(Cancel As Boolean)
    If isExists("tbl_Area_Manager", "T_AmName", Trim(txtName), " AND T_AmCode<> '" & Trim(txtCode) & "' AND T_Activestatus ='0'", True) Then Cancel = True
End Sub

Private Function doPrintAreaManager()
'Dim Report As New Areamanagerrpt
Dim frmviewer As New frmReport
Dim adrsarea As New ADODB.Recordset
Dim strsql As String

    strsql = " Select N_RecordId,T_AmCode,T_AmName FROM tbl_Area_Manager "
    Call doSqlSelect(strsql, adrsarea)
    
    If adrsarea.RecordCount > 0 Then
       'Report.Database.Tables(1).SetDataSource adrsarea
       'frmviewer.CRCommonViewer.ReportSource = Report
       Screen.MousePointer = vbHourglass
       'frmviewer.CRCommonViewer.ViewReport
       Call dofrmPosition(frmviewer)
       Screen.MousePointer = vbDefault
    Else
       mdifrmCSMS.staCsms.Panels(1).Text = doMsgDisplay("ASSL2007")
    End If
    
Set adrsarea = Nothing
End Function
