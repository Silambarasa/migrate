VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmLstVew4model 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "List of Values"
   ClientHeight    =   5460
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4320
   FillColor       =   &H00C0E0FF&
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H00FFFF80&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5460
   ScaleWidth      =   4320
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraLov 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5415
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   4335
      Begin VB.TextBox txttype 
         Height          =   285
         Left            =   1440
         TabIndex        =   6
         Text            =   "Text1"
         Top             =   240
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtmake 
         Height          =   285
         Left            =   240
         TabIndex        =   5
         Text            =   "Text1"
         Top             =   240
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "Close"
         Height          =   255
         Left            =   3240
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   240
         Width           =   855
      End
      Begin MSComctlLib.ListView lvwCommon 
         Height          =   4335
         Left            =   120
         TabIndex        =   3
         Top             =   960
         Width           =   4095
         _ExtentX        =   7223
         _ExtentY        =   7646
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   0   'False
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         HotTracking     =   -1  'True
         HoverSelection  =   -1  'True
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
         NumItems        =   1
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Object.Width           =   3087
         EndProperty
      End
      Begin VB.TextBox txtfindtext 
         BackColor       =   &H80000018&
         Height          =   285
         Left            =   840
         TabIndex        =   0
         Top             =   585
         Width           =   3375
      End
      Begin VB.Label lblLov 
         Caption         =   "Search"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   2
         Top             =   600
         Width           =   735
      End
   End
End
Attribute VB_Name = "frmLstVew4model"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Program for displaying the Popup List of the required data
'Programmer   : Joseph John
'Date Created : 03-Dec-2002

Option Explicit
'Events Division
Private Sub cmdClose_Click()
Unload Me
Call doenableImage
End Sub

Private Sub Form_Activate()
    If txtfindtext.Enabled Then txtfindtext.SetFocus
End Sub

Private Sub Form_Load()
    Call doFormSettings(Me)
    Call doDisableImage
    
End Sub

Private Sub lvwcommon_Click()
    txtfindtext_KeyPress (13)
End Sub

Private Sub lvwCommon_GotFocus()
    txtfindtext.SetFocus
End Sub

Private Sub lvwcommon_KeyDown(KeyCode As Integer, Shift As Integer)
    Call doDatamovetotxtbox
End Sub

Private Sub txtfindtext_Change()
domsgclear
Dim strsql As String
Dim intidxcode As Integer


strsql = " Select t_machinemodelname,N_recordid FROM Tbl_machine_model Where N_recordid not in (00811,00404,05418,00846,00400,00625,00402,00403,00406,00407,00408,00367,00707,00129,00712,00412,02237,03579,06028,00656,00413,00809,03152,03578,00646,04980,02257,02256,02259,03752,02253,02251,02252,00390,01086,00905,00789,00090,00395,00570,00671,01465,00096,04972,00109,04882,01493,00330,00814,00091,00111,00855,00854,03425,01494,04350,04991,02469,00115,04473,00953,02255,00692,00401,00652,00653,00943,00658,04688,00938,00944,00123,03151,01063,03505,00906,00612,02244,00546,01135,00640,00974,00572,00341,00392,00923,00393,00342,04046,00097,00396,00397,00098,00398,04501,02151,00920,00921,00651,00899,00962,00851,00734,00922,02241,00935,00384,00611,00887)" & _
             "and  t_mtype ='" & Trim(txttype) & "' And t_vendorname ='" & Trim(txtMake) & "' and t_machinemodelname like '%" & txtfindtext & "%'" & _
             " Order By t_machinemodelname "
            
  Call dolvwcommonaddnew(strsql)

    'txtPrdtModel = strSelName
    'lblprdmodel.Tag = strSelCode
'With lvwCommon
'     If .ListItems.count > 0 Then
'        Dim lstitmFound As ListItem
'
'        Set lstitmFound = .FindItem(Trim(txtfindtext.Text), lvwText, 1, lvwPartial)
'        If lstitmFound Is Nothing Then
'           txtfindtext.Text = Left(txtfindtext.Text, txtfindtext.SelStart)
''           Call doMsgDisplay("ASSL2007")
'        Else
'           intidxcode = lstitmFound.Index
'           lstitmFound.Selected = True
'           .ListItems.Item(intidxcode).EnsureVisible
'           Set lstitmFound = .GetFirstVisible
'        End If
'     End If
'End With

End Sub
Private Sub txtfindtext_GotFocus()
txtfindtext.SelStart = Len(txtfindtext)
End Sub
Private Sub txtfindtext_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 40 Then
    KeyCode = 0
    If lvwCommon.SelectedItem.Index + 1 <= lvwCommon.ListItems.count Then lvwCommon.ListItems.Item(lvwCommon.SelectedItem.Index + 1).Selected = 1
    lvwCommon.ListItems.Item(lvwCommon.SelectedItem.Index).EnsureVisible
    'txtfindtext = lvwCommon.SelectedItem
    'txtfindtext.SelLength = Len(txtfindtext)
    lvwCommon.SetFocus
ElseIf KeyCode = 38 Then
     KeyCode = 0
    If lvwCommon.SelectedItem.Index <> 1 Then lvwCommon.ListItems.Item(lvwCommon.SelectedItem.Index - 1).Selected = 1
    lvwCommon.ListItems.Item(lvwCommon.SelectedItem.Index).EnsureVisible
    txtfindtext = lvwCommon.SelectedItem
    txtfindtext.SelLength = Len(txtfindtext)
ElseIf KeyCode = vbKeyPageDown Then
       KeyCode = 0
       If lvwCommon.SelectedItem.Index + 17 >= lvwCommon.ListItems.count Then
          lvwCommon.ListItems.Item(lvwCommon.ListItems.count).Selected = 1
          If lvwCommon.SelectedItem.Index + 17 >= lvwCommon.ListItems.count Then lvwCommon.ListItems.Item(lvwCommon.ListItems.count).EnsureVisible Else lvwCommon.ListItems.Item(lvwCommon.SelectedItem.Index).EnsureVisible
       Else
         lvwCommon.ListItems.Item(lvwCommon.SelectedItem.Index + 17).Selected = 1
         If lvwCommon.SelectedItem.Index + 17 >= lvwCommon.ListItems.count Then lvwCommon.ListItems.Item(lvwCommon.ListItems.count).EnsureVisible Else lvwCommon.ListItems.Item(lvwCommon.SelectedItem.Index).EnsureVisible
      End If
      txtfindtext = lvwCommon.SelectedItem
      txtfindtext.SelLength = Len(txtfindtext)
ElseIf KeyCode = vbKeyPageUp Then
       KeyCode = 0
       If lvwCommon.SelectedItem.Index - 17 <= 0 Then
          lvwCommon.ListItems.Item(1).Selected = 1
          lvwCommon.ListItems.Item(1).EnsureVisible
       Else
         lvwCommon.ListItems.Item(lvwCommon.SelectedItem.Index - 17).Selected = 1
         If lvwCommon.SelectedItem.Index - 17 <= 0 Then lvwCommon.ListItems.Item(1).EnsureVisible Else lvwCommon.ListItems.Item(lvwCommon.SelectedItem.Index).EnsureVisible
      End If
      txtfindtext = lvwCommon.SelectedItem
      txtfindtext.SelLength = Len(txtfindtext)
End If
End Sub

Private Sub txtfindtext_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   If lvwCommon.SelectedItem <> "" Then
        'txtfindtext.Text = lvwCommon.SelectedItem.Text
        strSelName = lvwCommon.SelectedItem
        strSelCode = Mid(lvwCommon.SelectedItem.Key, 4)
        Unload Me
   End If
End If
End Sub

'Procedures Division
'For adding data into the Listview
Public Sub dolvwcommonadd(ByVal strsql As String, frmCaption As String, Optional strDefault As String, Optional blnShow As Boolean, Optional make As String, Optional ttype As String)

Dim adrsCommon As New ADODB.Recordset ' Recordset for Common Details Table
Dim lstcolHead As ColumnHeader
Dim lstItmAdd As ListItem
Dim iLoop As Integer
txtMake = ""
txttype = ""
txtMake = make
txttype = ttype
strSelName = ""
strSelCode = ""

Call domsgclear
Call doSqlSelect(strsql, adrsCommon)
If adrsCommon.RecordCount > 0 Then
    adrsCommon.MoveFirst
    adrsCommon.Filter = adrsCommon(0).Name & " = '" & strDefault & "'"
    If adrsCommon.RecordCount = 1 Then
        strSelName = adrsCommon(0)
        strSelCode = adrsCommon(1)
        If Not blnShow Then
           Set adrsCommon = Nothing
           Unload Me
           Exit Sub
        Else
           adrsCommon.Filter = ""
        End If
    Else
        adrsCommon.Filter = ""
    End If
    Me.Caption = IIf(frmCaption <> "", frmCaption, "List Of Values")
    With lvwCommon
         .ListItems.Clear
         .ColumnHeaders.Clear
         Set lstcolHead = .ColumnHeaders.Add(1, , frmCaption)
         .ColumnHeaders.Item(1).Width = .Width - 100
         If adrsCommon.RecordCount > 0 Then
            adrsCommon.MoveFirst
            While Not adrsCommon.EOF
                  Set lstItmAdd = .ListItems.Add(, "Key" & Trim(adrsCommon.Fields(1)), Trim(adrsCommon.Fields(0)))
                  adrsCommon.MoveNext
            Wend
         Else
                Set adrsCommon = Nothing
                Unload Me
         End If
         Set lstItmAdd = Nothing
    End With
    If strDefault <> "" Then
       txtfindtext = ""
       For iLoop = 1 To Len(strDefault)
           txtfindtext = txtfindtext & Mid(strDefault, iLoop, 1)
       Next
    End If
    Set lstItmAdd = Nothing
    Set lstcolHead = Nothing
   
frmLstVew.Left = 7500
frmLstVew.Top = 1500
     adrsCommon.MoveFirst
     If Len(strDefault) > 0 Then
    adrsCommon.Filter = adrsCommon(0).Name & " like '%" & strDefault & "%'"
    End If
    If adrsCommon.RecordCount <> 0 Then
Me.Show 1
End If
Else
   Call doMsgDisplay("ASSL2007")
'   glblintLovStatus = -1
   Set adrsCommon = Nothing
   Unload Me
End If
Set adrsCommon = Nothing
End Sub
Private Sub doUnload()
Unload Me
End Sub
Private Sub doDatamovetotxtbox()
'txtfindtext.Text = lvwCommon.SelectedItem.Text
'strSelName = lvwCommon.SelectedItem
'strSelCode = Mid(lvwCommon.SelectedItem.Key, 4)
End Sub
'Procedures Division
'For adding data into the Listview
Public Sub dolvwcommonaddnew(ByVal strsql As String)

Dim adrsCommon As New ADODB.Recordset ' Recordset for Common Details Table
Dim lstcolHead As ColumnHeader
Dim lstItmAdd As ListItem
Dim iLoop As Integer

strSelName = ""
strSelCode = ""

Call domsgclear
Call doSqlSelect(strsql, adrsCommon)
If adrsCommon.RecordCount > 0 Then
    adrsCommon.MoveFirst
    'adrsCommon.Filter = adrsCommon(0).Name & " = '" & strDefault & "'"
    If adrsCommon.RecordCount = 1 Then
        strSelName = adrsCommon(0)
        strSelCode = adrsCommon(1)
'        If Not blnShow Then
'           Set adrsCommon = Nothing
'           Unload Me
'           Exit Sub
'        Else
'           adrsCommon.Filter = ""
'        End If
    Else
        adrsCommon.Filter = ""
    End If
    'Me.Caption = IIf(frmCaption <> "", frmCaption, "List Of Values")
    With lvwCommon
         .ListItems.Clear
         '.ColumnHeaders.Clear
         'Set lstcolHead = .ColumnHeaders.Add(1, , frmCaption)
         '.ColumnHeaders.Item(1).Width = .Width - 100
         If adrsCommon.RecordCount > 0 Then
            adrsCommon.MoveFirst
            While Not adrsCommon.EOF
                  Set lstItmAdd = .ListItems.Add(, "Key" & Trim(adrsCommon.Fields(1)), Trim(adrsCommon.Fields(0)))
                  adrsCommon.MoveNext
            Wend
         Else
                Set adrsCommon = Nothing
                Unload Me
         End If
         Set lstItmAdd = Nothing
    
    End With
     lvwCommon.Refresh
'    If strDefault <> "" Then
'       txtfindtext = ""
'       For iLoop = 1 To Len(strDefault)
'           txtfindtext = txtfindtext & Mid(strDefault, iLoop, 1)
'       Next
'    End If
    Set lstItmAdd = Nothing
    Set lstcolHead = Nothing
   
frmLstVew.Left = 7500
frmLstVew.Top = 1500
    
'Me.Show 1
Else
   Call doMsgDisplay("ASSL2007")
'   glblintLovStatus = -1
   Set adrsCommon = Nothing
   Unload Me
End If
Set adrsCommon = Nothing
End Sub
