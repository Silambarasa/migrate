VERSION 5.00
Begin VB.Form frmLogin 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   3705
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   7650
   ControlBox      =   0   'False
   FillStyle       =   0  'Solid
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9.75
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   FontTransparent =   0   'False
   ForeColor       =   &H00000000&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   247
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   510
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtPWD 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   5760
      MaxLength       =   10
      PasswordChar    =   "*"
      TabIndex        =   1
      Tag             =   "Password"
      Top             =   1920
      Width           =   1500
   End
   Begin VB.TextBox txtUid 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   5760
      MaxLength       =   10
      TabIndex        =   0
      Tag             =   "User Name"
      Top             =   1470
      Width           =   1500
   End
   Begin VB.Image imgCancel 
      Height          =   255
      Left            =   6420
      Picture         =   "frmLogin.frx":0000
      Top             =   2520
      Width           =   840
   End
   Begin VB.Image imgOk 
      Height          =   255
      Left            =   5760
      Picture         =   "frmLogin.frx":0ACD
      Top             =   2520
      Width           =   495
   End
   Begin VB.Image imgBack 
      Appearance      =   0  'Flat
      Height          =   3825
      Left            =   -15
      Picture         =   "frmLogin.frx":1223
      Top             =   -120
      Width           =   7680
   End
   Begin VB.Label lblClasp 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   " c"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   150
      Index           =   3
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Visible         =   0   'False
      Width           =   120
   End
End
Attribute VB_Name = "frmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Program for User Login
'Programmer         : Joseph John
'Date Created       : 07.Jan.2003
'Date Completed     : 07.Jan.2003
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
    Call doDbConnect
End Sub

Private Sub imgCancel_Click()
    End
End Sub

Private Sub imgOk_Click()
     Call doUserchk
End Sub

Private Sub txtPWD_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   Call doUserchk
End If
End Sub

Private Sub txtUid_GotFocus()
   txtUid.SelStart = Len(txtUid)
End Sub
Private Sub txtPWD_GotFocus()
    txtPWD.SelStart = Len(txtPWD)
End Sub

'Procedure Division
'Procedure to check for a valid uesr
Private Sub doUserchk()
Dim adrsUser As New ADODB.Recordset
Dim adrsUsrAccLvl As New ADODB.Recordset

Dim intEmpt As Integer
Dim strCheck As String

   If getformValidate(Me, txtUid, txtPWD) = False Then Exit Sub
   strsql = " Select T_UserName,T_Userid,T_PassWord,T_Access from tbl_User Where " & _
            " T_Userid ='" & Trim(txtUid) & "' And T_PassWord ='" & Trim(txtPWD) & "'"

   Call doSqlSelect(strsql, adrsUser)
   If adrsUser.RecordCount > 0 Then
      If adrsUser("T_UserName") <> "" Then udtUserInfo.userName = adrsUser("T_UserName")
      If adrsUser("T_Userid") <> "" Then udtUserInfo.userId = adrsUser("T_Userid")
      If adrsUser("T_PassWord") <> "" Then udtUserInfo.userPWD = adrsUser("T_PassWord")
      If adrsUser("T_Access") <> "" Then udtUserInfo.userAccLevel = adrsUser("T_Access")
      Me.Hide
      mdifrmCSMS.Show
      mdifrmCSMS.staCsms.Panels(2) = udtUserInfo.userName
      mdifrmCSMS.staCsms.Panels(3) = udtUserInfo.userId
      mdifrmCSMS.staCsms.Panels(4) = Format(glblServerDate, "ddd dd-MMM-yyyy")
      
      If Mid(udtUserInfo.userAccLevel, 1, 1) = 1 Then mdifrmCSMS.lstMaster.Enabled = True Else mdifrmCSMS.lstMaster.Enabled = False
      If Mid(udtUserInfo.userAccLevel, 2, 1) = 1 Then mdifrmCSMS.lstContract.Enabled = True Else mdifrmCSMS.lstContract.Enabled = False
      If Mid(udtUserInfo.userAccLevel, 3, 1) = 1 Then mdifrmCSMS.lstCall.Enabled = True Else mdifrmCSMS.lstCall.Enabled = False
      If Mid(udtUserInfo.userAccLevel, 4, 1) = 1 Then mdifrmCSMS.lstInventory.Enabled = True Else mdifrmCSMS.lstInventory.Enabled = False
      If Mid(udtUserInfo.userAccLevel, 5, 1) = 1 Then mdifrmCSMS.lstBilling.Enabled = True Else mdifrmCSMS.lstBilling.Enabled = False
      If Mid(udtUserInfo.userAccLevel, 6, 1) = 1 Then mdifrmCSMS.lstAdmin.Enabled = True Else mdifrmCSMS.lstAdmin.Enabled = False
      
      
    
   Else
      txtPWD = ""
      txtUid.SetFocus
   End If
Set adrsUser = Nothing
End Sub


