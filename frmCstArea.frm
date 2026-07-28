VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmCstArea 
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   7335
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
   ScaleHeight     =   7335
   ScaleWidth      =   11970
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraArea 
      BorderStyle     =   0  'None
      Height          =   3135
      Left            =   600
      TabIndex        =   16
      Top             =   2280
      Visible         =   0   'False
      Width           =   6255
      Begin VB.TextBox txtLocation 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   30
         TabIndex        =   9
         Tag             =   "Location Name"
         Top             =   1320
         Width           =   3015
      End
      Begin VB.ComboBox cboloc 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   2160
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Tag             =   "City Type"
         Top             =   2040
         Width           =   1935
      End
      Begin VB.TextBox txtName 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   30
         TabIndex        =   10
         Tag             =   "Manager's Name"
         Top             =   1680
         Width           =   3000
      End
      Begin VB.TextBox txtCode 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         Locked          =   -1  'True
         MaxLength       =   5
         TabIndex        =   7
         Tag             =   "Country Name"
         Top             =   600
         Width           =   615
      End
      Begin VB.TextBox txtArea 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2160
         MaxLength       =   200
         TabIndex        =   8
         Tag             =   "Area Name"
         Top             =   960
         Width           =   3255
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "Cancel"
         CausesValidation=   0   'False
         Height          =   315
         Left            =   4920
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   2640
         Width           =   975
      End
      Begin VB.CommandButton cmdOk 
         Caption         =   "Ok"
         Height          =   315
         Left            =   3840
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   2640
         Width           =   975
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   12
         Left            =   1920
         TabIndex        =   29
         Top             =   1680
         Width           =   105
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   1
         Left            =   1920
         TabIndex        =   28
         Top             =   2160
         Width           =   105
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
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   2
         Left            =   1920
         TabIndex        =   27
         Top             =   1320
         Width           =   105
      End
      Begin VB.Label lblLocation 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Location"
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
         TabIndex        =   26
         Top             =   1335
         Width           =   840
      End
      Begin VB.Label Label1 
         Caption         =   "City Location"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   360
         TabIndex        =   24
         Top             =   2070
         Width           =   1455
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
         TabIndex        =   23
         Top             =   1695
         Width           =   1455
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
         TabIndex        =   22
         Top             =   615
         Width           =   495
      End
      Begin VB.Label lblArea 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Area Name"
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
         TabIndex        =   21
         Top             =   975
         Width           =   1065
      End
      Begin VB.Image imgHelpManage 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   5160
         Stretch         =   -1  'True
         Top             =   1680
         Width           =   255
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   1920
         TabIndex        =   20
         Top             =   960
         Width           =   105
      End
      Begin VB.Label lblReq 
         AutoSize        =   -1  'True
         Caption         =   "Required"
         Height          =   195
         Index           =   3
         Left            =   480
         TabIndex        =   19
         Top             =   2580
         Width           =   765
      End
      Begin VB.Label lblStar 
         AutoSize        =   -1  'True
         Caption         =   "*"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   3
         Left            =   360
         TabIndex        =   18
         Top             =   2580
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
         TabIndex        =   17
         Top             =   240
         Width           =   855
      End
      Begin VB.Shape Shape3 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   2895
         Left            =   120
         Top             =   120
         Width           =   6015
      End
   End
   Begin VB.Frame fraPanel 
      BorderStyle     =   0  'None
      Height          =   6975
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12015
      Begin VB.TextBox txtcstloc 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   4560
         MaxLength       =   30
         TabIndex        =   32
         Tag             =   "Area Name"
         Top             =   600
         Width           =   1815
      End
      Begin VB.TextBox txtcstarea 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1200
         MaxLength       =   30
         TabIndex        =   30
         Tag             =   "Area Name"
         Top             =   600
         Width           =   1575
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "View"
         Height          =   255
         Index           =   3
         Left            =   3843
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   1320
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Close"
         Height          =   255
         Index           =   5
         Left            =   6405
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   1320
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Print"
         Height          =   255
         Index           =   4
         Left            =   5124
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   1320
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Delete"
         Enabled         =   0   'False
         Height          =   255
         Index           =   2
         Left            =   2562
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   1320
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Modify"
         Height          =   255
         Index           =   1
         Left            =   1281
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   1320
         Width           =   1000
      End
      Begin VB.CommandButton cmdAction 
         Caption         =   "Insert"
         Height          =   255
         Index           =   0
         Left            =   0
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   1320
         Width           =   1000
      End
      Begin MSComctlLib.ListView lvwArea 
         Height          =   5175
         Left            =   0
         TabIndex        =   14
         Top             =   1680
         Width           =   8535
         _ExtentX        =   15055
         _ExtentY        =   9128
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
         NumItems        =   8
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Text            =   "Sr.No"
            Object.Width           =   1235
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "Code"
            Object.Width           =   1411
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "Area"
            Object.Width           =   4234
         EndProperty
         BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   3
            Text            =   "Area Manager"
            Object.Width           =   0
         EndProperty
         BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   4
            Text            =   "City Flag"
            Object.Width           =   1764
         EndProperty
         BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   5
            Text            =   "AmCode"
            Object.Width           =   0
         EndProperty
         BeginProperty ColumnHeader(7) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   6
            Text            =   "Location"
            Object.Width           =   4410
         EndProperty
         BeginProperty ColumnHeader(8) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   7
            Text            =   "SID"
            Object.Width           =   0
         EndProperty
      End
      Begin MSComctlLib.ListView lstCommon 
         Height          =   5175
         Left            =   8520
         TabIndex        =   25
         Top             =   1680
         Visible         =   0   'False
         Width           =   3255
         _ExtentX        =   5741
         _ExtentY        =   9128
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
            Text            =   "AREA LIST"
            Object.Width           =   7056
         EndProperty
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "SEARCH"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   2880
         TabIndex        =   34
         Top             =   360
         Width           =   975
      End
      Begin VB.Shape Shape1 
         BorderColor     =   &H00008000&
         BorderWidth     =   2
         Height          =   855
         Left            =   120
         Top             =   360
         Width           =   6735
      End
      Begin VB.Label Label3 
         Caption         =   "Location"
         Height          =   255
         Left            =   3600
         TabIndex        =   33
         Top             =   600
         Width           =   855
      End
      Begin VB.Label Label2 
         Caption         =   "Cust Area"
         Height          =   255
         Left            =   240
         TabIndex        =   31
         Top             =   600
         Width           =   975
      End
      Begin VB.Label lblFormHeading 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "CUSTOMER AREA MASTER"
         ForeColor       =   &H00000080&
         Height          =   285
         Left            =   0
         TabIndex        =   15
         Top             =   0
         Width           =   11955
      End
   End
End
Attribute VB_Name = "frmCstArea"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Program for Area Manager Form
'Date Created  :    04-Dec-2002
'Programmer    :    Joseph John

Option Explicit
Dim strMode As String

Private Sub cboloc_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then Call doComboKdn(True, KeyCode)
    If KeyCode = 46 Then cboloc.ListIndex = -1
End Sub

Private Sub cmdAction_Click(Index As Integer)
Dim adraManager As New ADODB.Recordset
Dim strsql As String
Call doEnable(True)
'Call doClear(Me)
cboloc.ListIndex = -1
lblName.Tag = ""

    Select Case Index
           Case 0
                strMode = "INSERT"
                lstCommon.Visible = True
                strsql = " Select T_AmCode,T_AmName FROM tbl_Area_Manager Where T_Activestatus ='0' "
                Call doSqlSelect(strsql, adraManager)
                If adraManager.RecordCount = 1 Then
                   If adraManager("T_AmName") <> "" Then txtName = adraManager("T_AmName")
                   If adraManager("T_AmCode") <> "" Then lblName.Tag = adraManager("T_AmCode")
                   
                End If
               ' txtLocation = udtsourceInfo.strSourceName
                
                
           Case 1
                strMode = "MODIFY"
                If lvwArea.SelectedItem Is Nothing Then Exit Sub
                Call doLoadrecord
                lstCommon.Visible = True
                
           Case 2
                strMode = "DELETE"
                If lvwArea.SelectedItem Is Nothing Then Exit Sub
                Call doLoadrecord
                Call doEnable(False)
                
           Case 3
                strMode = "VIEW"
                If lvwArea.SelectedItem Is Nothing Then Exit Sub
                Call doLoadrecord
                Call doEnable(False)
                
           Case 4
                strMode = "PRINT"
                Call doPrintArea
                Exit Sub
                
           Case 5
                Unload Me
                Exit Sub
     End Select
     
Call doLockfrm(Me)
fraArea.Visible = True
fraArea.Enabled = True
lblTitleArea.Caption = strMode

End Sub

Private Function doLoadrecord()
    txtCode = lvwArea.SelectedItem.SubItems(1)
    txtArea = lvwArea.SelectedItem.SubItems(2)
    txtName = lvwArea.SelectedItem.SubItems(3)
    
    If lvwArea.SelectedItem.SubItems(4) <> "" Then
       cboloc = lvwArea.SelectedItem.SubItems(4)
    Else
       cboloc.ListIndex = -1
    End If
    
    lblName.Tag = lvwArea.SelectedItem.SubItems(5)
    txtLocation = lvwArea.SelectedItem.SubItems(6)
    lblLocation.Tag = lvwArea.SelectedItem.SubItems(7)
    
End Function

Private Function doEnable(blnFlag As Boolean)
'    txtCode.Enabled = blnFlag
    txtArea.Enabled = blnFlag
    txtName.Enabled = blnFlag
    cboloc.Enabled = blnFlag
    txtLocation.Enabled = blnFlag
    imgHelpLoc.Enabled = blnFlag
    imgHelpManage.Enabled = blnFlag
End Function


Private Sub cmdCancel_Click()
    fraArea.Visible = False
    lstCommon.Visible = False
    Call doUnlockfrm(Me)
End Sub

Private Sub cmdok_Click()
    If getformValidate(Me, txtArea, txtLocation) = False Then Exit Sub
    If lblLocation.Tag = udtsourceInfo.strSourceID Then
       If getformValidate(Me, txtName, cboloc) = False Then Exit Sub
    End If
    
    If strMode = "VIEW" Then
       Call doUnlockfrm(Me)
       fraArea.Visible = False
       Exit Sub
    End If
    
    If dodbUpdate Then
       Call doLoadList
       Call doUnlockfrm(Me)
       fraArea.Visible = False
       lstCommon.Visible = False
       txtcstarea = ""
       txtcstloc = ""
    End If
End Sub

Private Function dodbUpdate() As Boolean
Dim strCityFlag As String
Dim strCode As String
Dim strsql As String
    
    If cboloc.ListIndex = 0 Then strCityFlag = "I"
    If cboloc.ListIndex = 1 Then strCityFlag = "O"
    'MsgBox lbllocation.Tag
    Select Case strMode
           Case "INSERT"
                Call doDocgen("AREA", True)
                strCode = udtdocInfo.docNo
                      
                strsql = " Insert InTo tbl_CustArea (userid,n_recordid,T_AreaCode,T_AreaName,T_AmCode, " & _
                         " T_CityFlag,T_sourceid,D_updateddate,T_usercontrolid,T_Activestatus,T_Location) VALUES ( '" & udtUserInfo.userId & "'," & _
                         " " & udtdocInfo.docRecordNo & ",'" & strCode & "','" & Trim(txtArea) & "'," & _
                         " '" & lblName.Tag & "','" & strCityFlag & "','" & lblLocation.Tag & "'," & _
                         " " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " ," & _
                         " '" & udtUserInfo.userId & "','0','" & txtLocation & "')"
                        
                If doSqlInsert(strsql) Then
                   Call doMsgDisplay("ASSL2023")
                   dodbUpdate = True
                Else
                   Call doMsgDisplay("ASSL2016")
                   dodbUpdate = False
                End If
                
                If isExists("tbl_CustDept", "T_DeptName", Trim(txtArea), , False) Then Exit Function
                
                Call doDocgen("DEPT", True)
                strCode = udtdocInfo.docNo
                
                strsql = " Insert InTo tbl_CustDept (userid,n_recordid,T_DeptCode,T_DeptName, " & _
                         " T_sourceid,D_updateddate,T_usercontrolid, T_ActiveStatus) VALUES ( '" & udtUserInfo.userId & "'," & udtdocInfo.docRecordNo & "," & _
                         " '" & strCode & "','" & Trim(txtArea) & "','" & lblLocation.Tag & "'," & _
                         " " & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " ," & _
                         " '" & udtUserInfo.userId & "', '0')"
                        
                Call doSqlInsert(strsql)
                
                
           Case "MODIFY"
                strCode = lvwArea.SelectedItem.SubItems(1)
                                                                
                strsql = " Update tbl_CustArea SET T_AreaName='" & Trim(txtArea) & "', " & _
                         " T_AmCode ='" & lblName.Tag & "' ,T_CityFlag ='" & strCityFlag & "'," & _
                         " T_Location ='" & Trim(txtLocation) & "'," & _
                          " userid = '" & udtUserInfo.userId & "'," & _
                         " D_updateddate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " ," & _
                         " T_usercontrolid ='" & udtUserInfo.userId & "',T_sourceid =  '" & lblLocation.Tag & "' WHERE T_AreaCode ='" & strCode & "'"
                         
                If doSqlUpdate(strsql) Then
                   Call doMsgDisplay("ASSL2024")
                   dodbUpdate = True
                Else
                   Call doMsgDisplay("ASSL2016")
                   dodbUpdate = False
                End If
           Case "DELETE"
                strCode = lvwArea.SelectedItem.SubItems(1)
                
                strsql = " Update tbl_CustArea SET T_Activestatus='1', " & _
                           " userid = '" & udtUserInfo.userId & "'," & _
                         " D_updateddate =" & glblDateConnect & Format(glblServerDate, glblDateFormat) & glblDateConnect & " ," & _
                         " T_usercontrolid ='" & udtUserInfo.userId & "' WHERE T_AreaCode ='" & strCode & "'"
                         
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
    Call doUserListadd(cboloc, "In City", "Out City")
    Call doLoadList
End Sub
Private Function doLoadList()
Dim adrsRecord As New ADODB.Recordset
Dim lstItem  As ListItem
Dim strsql As String
    strsql = " Select a.T_AreaCode,a.T_AreaName,a.T_CityFlag,a.T_AmCode,a.T_Location,b.T_AmName as Man,a.T_sourceid FROM  " & _
             " tbl_CustArea as a,tbl_Area_Manager as b Where a.T_AmCode=b.T_AmCode and a.T_AreaCode not in (select acode from tbl_areadupli)  " & _
             " AND  a.T_Activestatus='0' "
    strsql = strsql & "  UNION  "
    strsql = strsql & " Select T_AreaCode,T_AreaName,T_CityFlag,T_AmCode,T_Location,'' as Man,T_sourceid FROM  " & _
             " tbl_CustArea  Where  (T_AmCode='' or T_AmCode is null) AND  T_Activestatus='0' and T_AreaCode not in (select acode from tbl_areadupli) order by T_AreaCode "


    Call doSqlSelect(strsql, adrsRecord)
    If adrsRecord.RecordCount > 0 Then
       adrsRecord.MoveFirst
       lvwArea.ListItems.Clear
       If adrsRecord.RecordCount > 0 Then
          adrsRecord.MoveFirst
          Do Until adrsRecord.EOF
             With lvwArea
                  Set lstItem = .ListItems.Add(, , adrsRecord.AbsolutePosition)
                  If Not IsNull(adrsRecord("T_AreaCode")) Then lstItem.SubItems(1) = adrsRecord("T_AreaCode")
                  If Not IsNull(adrsRecord("T_AreaName")) Then lstItem.SubItems(2) = adrsRecord("T_AreaName")
                  If Not IsNull(adrsRecord("Man")) Then lstItem.SubItems(3) = adrsRecord("Man")
                  If Not IsNull(adrsRecord("T_CityFlag")) Then
                         If adrsRecord("T_CityFlag") = "I" Then lstItem.SubItems(4) = cboloc.List(0)
                         If adrsRecord("T_CityFlag") = "O" Then lstItem.SubItems(4) = cboloc.List(1)
                  End If
                  If Not IsNull(adrsRecord("T_AmCode")) Then lstItem.SubItems(5) = adrsRecord("T_AmCode")
                  If Not IsNull(adrsRecord("T_Location")) Then lstItem.SubItems(6) = adrsRecord("T_Location")
                  If Not IsNull(adrsRecord("T_sourceid")) Then lstItem.SubItems(7) = adrsRecord("T_sourceid")
                 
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
   ' txtName = ""
    'lblName.Tag = ""
End Sub

Private Function doSellocation(blnFlag As Boolean)
Dim strsql As String
    strsql = " Select T_AName,T_sourceid FROM tbl_Area Order By T_AName "
      
    Call frmLstVew.dolvwcommonadd(strsql, "Location List", Replace(Trim(txtLocation), "'", "''"), blnFlag)
    txtLocation = strSelName
    lblLocation.Tag = strSelCode
        
End Function

Private Sub lvwArea_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
   ' When a ColumnHeader object is clicked, the ListView control is
   ' sorted by the subitems of that column.
   ' Set the SortKey to the Index of the ColumnHeader - 1
   lvwArea.SortKey = ColumnHeader.Index - 1
   ' Set Sorted to True to sort the list.
   lvwArea.Sorted = True
End Sub

Private Sub lvwArea_DblClick()
    Call cmdAction_Click(3)
End Sub

Private Sub txtArea_Change()
    Call doLoadFilterArea
End Sub

Private Sub txtArea_Validate(Cancel As Boolean)
    If isExists("tbl_CustArea", "T_AreaName", Trim(txtArea), " AND T_AreaCode<> '" & Trim(txtCode) & "' And T_Activestatus = '0' ", True) Then Cancel = True
End Sub

Private Sub imgHelpManage_Click()
    Call doSelManager(True)
End Sub

Private Function doSelManager(blnFlag As Boolean)
Dim strsql As String
    strsql = " Select T_AmName,T_AmCode FROM tbl_Area_Manager "
    Call frmLstVew.dolvwcommonadd(strsql, "Manager list", Replace(Trim(txtName), "'", "''"), blnFlag)
    txtName = strSelName
    lblName.Tag = strSelCode
    
End Function

Private Sub txtArea_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Function doLoadFilterArea()
Dim adrsRecord As New ADODB.Recordset
Dim lstItem  As ListItem
Dim strsql As String
    strsql = " Select T_AreaCode,T_AreaName FROM  tbl_CustArea Where  T_AreaName like '" & Trim(txtArea) & "%' " & _
             " AND  T_Activestatus='0'"
    Call doSqlSelect(strsql, adrsRecord)
    lstCommon.ListItems.Clear
    If adrsRecord.RecordCount > 0 Then
       adrsRecord.MoveFirst
       If adrsRecord.RecordCount > 0 Then
          adrsRecord.MoveFirst
          Do Until adrsRecord.EOF
             Set lstItem = lstCommon.ListItems.Add(, "KEY" & adrsRecord("T_AreaCode"), adrsRecord("T_AreaName"))
             adrsRecord.MoveNext
          Loop
       End If
    End If
    
Set adrsRecord = Nothing
Set lstItem = Nothing
End Function


Private Sub txtCode_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtcstarea_Change()
Call doLoadList4search
End Sub

Private Sub txtcstloc_Change()
Call doLoadList4search
End Sub

Private Sub txtLocation_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtLocation_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 Then
       txtName = ""
       lblName.Tag = ""
    End If
End Sub

Private Sub TxtLocation_Validate(Cancel As Boolean)
    If Trim(txtLocation) <> "" Then Call doSellocation(False)
End Sub

Private Sub txtName_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtName_Validate(Cancel As Boolean)
    If Trim(txtName) <> "" Then Call doSelManager(False)
End Sub

Private Function doPrintArea()
'Dim Report As New Custarearpt
Dim frmviewer As New frmReport
Dim adrsarea As New ADODB.Recordset
Dim strsql As String

    strsql = " Select T_AreaCode,T_AreaName,T_AmName FROM tbl_CustArea, tbl_Area_Manager where tbl_CustArea.T_AmCode = tbl_Area_Manager.T_AmCode"
    Call doSqlSelect(strsql, adrsarea)
    
    If adrsarea.RecordCount > 0 Then
      ' Report.Database.Tables(1).SetDataSource adrsarea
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

Private Function doLoadList4search()
Dim adrsRecord As New ADODB.Recordset
Dim lstItem  As ListItem
Dim strsql As String
    strsql = " Select a.T_AreaCode,a.T_AreaName,a.T_CityFlag,a.T_AmCode,a.T_Location,b.T_AmName as Man,a.T_sourceid FROM  " & _
             " tbl_CustArea as a,tbl_Area_Manager as b Where a.T_AmCode=b.T_AmCode  " & _
             " AND  a.T_Activestatus='0' "
    strsql = strsql & "  UNION  "
    strsql = strsql & " Select T_AreaCode,T_AreaName,T_CityFlag,T_AmCode,T_Location,'' as Man,T_sourceid FROM  " & _
             " tbl_CustArea  Where  (T_AmCode='' or T_AmCode is null) AND  T_Activestatus='0' order by T_AreaCode "


    Call doSqlSelect(strsql, adrsRecord)
    Dim strsqlflr As String
    If (Len(txtcstarea) > 0 And Len(txtcstloc) > 0) Then
    strsqlflr = "T_AreaName like '%" & txtcstarea & "%' and T_Location like '%" & txtcstloc & "%' "
    ElseIf (Len(txtcstarea) > 0) Then
    strsqlflr = "T_AreaName like '%" & txtcstarea & "%'"
    ElseIf (Len(txtcstloc) > 0) Then
     strsqlflr = "T_Location like '%" & txtcstloc & "%'"
    End If
    adrsRecord.Filter = strsqlflr
    If adrsRecord.RecordCount > 0 Then
       adrsRecord.MoveFirst
       lvwArea.ListItems.Clear
       If adrsRecord.RecordCount > 0 Then
          adrsRecord.MoveFirst
          Do Until adrsRecord.EOF
             With lvwArea
                  Set lstItem = .ListItems.Add(, , adrsRecord.AbsolutePosition)
                  If Not IsNull(adrsRecord("T_AreaCode")) Then lstItem.SubItems(1) = adrsRecord("T_AreaCode")
                  If Not IsNull(adrsRecord("T_AreaName")) Then lstItem.SubItems(2) = adrsRecord("T_AreaName")
                  If Not IsNull(adrsRecord("Man")) Then lstItem.SubItems(3) = adrsRecord("Man")
                  If Not IsNull(adrsRecord("T_CityFlag")) Then
                         If adrsRecord("T_CityFlag") = "I" Then lstItem.SubItems(4) = cboloc.List(0)
                         If adrsRecord("T_CityFlag") = "O" Then lstItem.SubItems(4) = cboloc.List(1)
                  End If
                  If Not IsNull(adrsRecord("T_AmCode")) Then lstItem.SubItems(5) = adrsRecord("T_AmCode")
                  If Not IsNull(adrsRecord("T_Location")) Then lstItem.SubItems(6) = adrsRecord("T_Location")
                  If Not IsNull(adrsRecord("T_sourceid")) Then lstItem.SubItems(7) = adrsRecord("T_sourceid")
                 
             End With
             adrsRecord.MoveNext
          Loop
       End If
    End If
    
Set adrsRecord = Nothing
Set lstItem = Nothing
End Function

