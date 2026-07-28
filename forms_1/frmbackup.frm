VERSION 5.00
Begin VB.Form frmbackup 
   BorderStyle     =   0  'None
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7650
   FillColor       =   &H8000000F&
   LinkTopic       =   "Form2"
   ScaleHeight     =   3195
   ScaleWidth      =   7650
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   495
      Left            =   4080
      TabIndex        =   2
      Top             =   960
      Width           =   2055
   End
   Begin VB.CommandButton cmdBackUp 
      Caption         =   "Back Up"
      Height          =   495
      Left            =   720
      TabIndex        =   1
      Top             =   960
      Width           =   2055
   End
   Begin VB.Shape Shape4 
      BorderColor     =   &H00008000&
      BorderWidth     =   2
      Height          =   1665
      Left            =   120
      Top             =   480
      Width           =   6615
   End
   Begin VB.Label lblFormHeading 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "BACK UP PROCESS"
      ForeColor       =   &H00000080&
      Height          =   285
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6675
   End
End
Attribute VB_Name = "frmbackup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private Function copy_data()
Dim SourceFile As String
Dim DestinationFile As String
         On Error GoTo Cmdprocced_error
         Dim result As Long
         Dim fileop As SHFILEOPSTRUCT
'         Set rs = Db.Execute("select T_Csms_Master_Path,t_new_structure_Path,t_BackUp_Csms_Path from Tbl_source")
         'SourceFile = rs.Fields("t_new_structure_Path")
         SourceFile = App.Path & "\main\csms.mdb"
         DestinationFile = udtsourceInfo.strBCSMSPath
         With fileop
            .hwnd = Me.hwnd
            .wFunc = FO_COPY
            .pFrom = SourceFile & vbNullChar & vbNullChar
            'The directory or filename(s) to copy into terminated in 2
            'nulls.
            .pTo = DestinationFile & vbNullChar & vbNullChar
            '.pTo = selected_drive & "account6\" & vbNullChar &

            .fFlags = FOF_FILESONLY  ' or FOF_SIMPLEPROGRESS
            result = SHFileOperation(fileop)
          End With
          If result = 0 Then MsgBox "DataBase Backup Process Over", vbOKOnly + vbInformation, "CSMS"
          Exit Function
          
Cmdprocced_error:
     If result <> 0 Then        'Operation failed
           MsgBox result, , "Copy Operation Failed"
           Exit Function
     Else
          If fileop.fAnyOperationsAborted <> 0 Then
             MsgBox fileop.fAnyOperationsAborted, , "Operation Aborted"
           End If
           Exit Function
     End If
     MsgBox Err.Description
     Exit Function

End Function

Private Sub cmdBackUp_Click()
    Call copy_data
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub Form_Load()
'    Call doFormSettings(Me)

End Sub
