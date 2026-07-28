VERSION 5.00
Begin VB.Form frmlogin 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   4065
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7575
   FillColor       =   &H00FFFFFF&
   FillStyle       =   0  'Solid
   FontTransparent =   0   'False
   LinkTopic       =   "Form1"
   Picture         =   "frmLogin.frx":0000
   ScaleHeight     =   4065
   ScaleWidth      =   7575
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdcancel 
      Appearance      =   0  'Flat
      Caption         =   "CANCEL"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5880
      MaskColor       =   &H00FFFFFF&
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2520
      UseMaskColor    =   -1  'True
      Width           =   1095
   End
   Begin VB.CommandButton cmdok 
      Caption         =   "OK"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4560
      TabIndex        =   2
      Top             =   2520
      Width           =   1215
   End
   Begin VB.TextBox TXTPWD 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   5520
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   2040
      Width           =   1215
   End
   Begin VB.TextBox TXTUID 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   5520
      TabIndex        =   0
      Top             =   1680
      Width           =   1215
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   495
      Left            =   120
      TabIndex        =   6
      Top             =   3360
      Width           =   5055
   End
   Begin VB.Image Image1 
      Height          =   870
      Left            =   3720
      Picture         =   "frmLogin.frx":3DDD
      Top             =   0
      Width           =   2250
   End
   Begin VB.Label Label2 
      BackColor       =   &H80000003&
      Caption         =   "Password"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4440
      TabIndex        =   5
      Top             =   2040
      Width           =   975
   End
   Begin VB.Label Label1 
      BackColor       =   &H80000003&
      Caption         =   "User ID"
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
      Left            =   4440
      TabIndex        =   4
      Top             =   1680
      Width           =   855
   End
End
Attribute VB_Name = "frmlogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Dim strPwd As String
Dim strsql As String

Private Sub Form_Activate()
    Call doClear(Me)
End Sub

'Events Division
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub Form_Load()
'If Trim(App.Path) <> "C:\CSMS" Then
'  MsgBox "Please copy exe to C:\CSMS Folder"
'  End
'  End If
Dim adrsselect As New ADODB.Recordset
Call SetDateTime
    Call doDbConnect
    Call doSqlSelect("select t_aname from tbl_source", adrsselect)
    Label3.Caption = "IT Helpdesk HO-CSMS"
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub
Private Sub cmdok_Click()
     Call doUserchk
End Sub
Private Sub txtPWD_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   Call doUserchk
End If
End Sub

Private Sub txtUid_GotFocus()
   TXTUID.SelStart = Len(TXTUID)
End Sub
Private Sub txtPWD_GotFocus()
    TXTPWD.SelStart = Len(TXTPWD)
End Sub

'Procedure Division
'Procedure to check for a valid uesr
Private Sub doUserchk()
Dim adrsUser As New ADODB.Recordset
Dim adrsUsrAccLvl As New ADODB.Recordset
Dim intEmpt As Integer
Dim strCheck As String

   If getformValidate(Me, TXTUID, TXTPWD) = False Then Exit Sub
   strsql = " Select T_UserName,T_Userid,T_PassWord,T_Access from tbl_User Where " & _
            " T_Userid ='" & Trim(TXTUID) & "' And convert(varchar(500),DecryptByPassPhrase('key', t_password )) ='" & Trim(TXTPWD) & "' and T_Activestatus = 0"

   Call doSqlSelect(strsql, adrsUser)
   If adrsUser.RecordCount > 0 Then
      If adrsUser("T_UserName") <> "" Then udtUserInfo.userName = adrsUser("T_UserName")
      If adrsUser("T_Userid") <> "" Then udtUserInfo.userId = adrsUser("T_Userid")
      'If adrsUser("T_PassWord") <> "" Then udtUserInfo.userPWD = adrsUser("T_PassWord")
      If adrsUser("T_Access") <> "" Then udtUserInfo.userAccLevel = adrsUser("T_Access")
      Me.Hide
      
           
      mdifrmCSMS.Show
      mdifrmCSMS.staCsms.Panels(2) = udtUserInfo.userName
      mdifrmCSMS.staCsms.Panels(3) = udtUserInfo.userId
      'mdifrmCSMS.staCsms.Panels(4) = Format(glblServerDate, "ddd dd-MMM-yyyy")
      
      If Mid(udtUserInfo.userAccLevel, 1, 1) = 1 Then mdifrmCSMS.lstMaster.Enabled = True Else mdifrmCSMS.lstMaster.Enabled = False
      If Mid(udtUserInfo.userAccLevel, 2, 1) = 1 Then mdifrmCSMS.lstContract.Enabled = True Else mdifrmCSMS.lstContract.Enabled = False
      If Mid(udtUserInfo.userAccLevel, 3, 1) = 1 Then mdifrmCSMS.lstCall.Enabled = True Else mdifrmCSMS.lstCall.Enabled = False
      If Mid(udtUserInfo.userAccLevel, 4, 1) = 1 Then mdifrmCSMS.lstInventory.Enabled = True Else mdifrmCSMS.lstInventory.Enabled = False
      If Mid(udtUserInfo.userAccLevel, 5, 1) = 1 Then mdifrmCSMS.lstBilling.Enabled = True Else mdifrmCSMS.lstBilling.Enabled = False
      If Mid(udtUserInfo.userAccLevel, 6, 1) = 1 Then mdifrmCSMS.lstAdmin.Enabled = True Else mdifrmCSMS.lstAdmin.Enabled = False
      
    
   Else
      MsgBox "wrong password/userid, please try again"
      TXTPWD = ""
      TXTUID.SetFocus
   End If
Set adrsUser = Nothing
End Sub


