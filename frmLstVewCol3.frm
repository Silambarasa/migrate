VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmLstVewCol3 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "List of Values"
   ClientHeight    =   3765
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7455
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
   ScaleHeight     =   3765
   ScaleWidth      =   7455
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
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
      Height          =   3735
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   7335
      Begin VB.CommandButton cmdClose 
         Caption         =   "Close"
         Height          =   300
         Left            =   6240
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   240
         Width           =   1000
      End
      Begin MSComctlLib.ListView lvwCommon 
         Height          =   2655
         Left            =   120
         TabIndex        =   3
         Top             =   960
         Width           =   7095
         _ExtentX        =   12515
         _ExtentY        =   4683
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
         NumItems        =   2
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Text            =   "City"
            Object.Width           =   3087
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "State"
            Object.Width           =   2540
         EndProperty
      End
      Begin VB.TextBox txtfindtext 
         BackColor       =   &H80000018&
         Height          =   285
         Left            =   840
         TabIndex        =   0
         Top             =   585
         Width           =   6375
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
Attribute VB_Name = "frmLstVewCol3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Program for displaying the Popup List of the required data
'Programmer         : Joseph John
'Date Created       : 08.12.2002

Option Explicit
Dim adrsCommon As New ADODB.Recordset ' Recordset for Common Details Table

'Events Division
Private Sub cmdClose_Click()
Call doUnload
Call doenableImage
End Sub

Private Sub Form_Activate()
If txtfindtext.Enabled Then txtfindtext.SetFocus
End Sub

Private Sub Form_Load()
Call doFormSettings(Me)
Call doDisableImage
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Set adrsCommon = Nothing
    domsgclear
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
Dim intidxcode As Integer
With lvwCommon
     If .ListItems.Count > 0 Then
        Dim lstitmFound As ListItem
        Set lstitmFound = .FindItem(Trim(txtfindtext.Text), lvwText, 1, lvwPartial)
        If lstitmFound Is Nothing Then
           txtfindtext.Text = Left(txtfindtext.Text, txtfindtext.SelStart)
           Call doMsgDisplay("ASSL2007")
        Else
           intidxcode = lstitmFound.Index
           lstitmFound.Selected = True
           .ListItems.Item(intidxcode).EnsureVisible
           Set lstitmFound = .GetFirstVisible
        End If
     End If
End With
End Sub
Private Sub txtfindtext_GotFocus()
txtfindtext.SelStart = Len(txtfindtext)
End Sub
Private Sub txtfindtext_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 40 Then
    KeyCode = 0
    If lvwCommon.SelectedItem.Index + 1 <= lvwCommon.ListItems.Count Then lvwCommon.ListItems.Item(lvwCommon.SelectedItem.Index + 1).Selected = 1
    lvwCommon.ListItems.Item(lvwCommon.SelectedItem.Index).EnsureVisible
    txtfindtext = lvwCommon.SelectedItem
    txtfindtext.SelLength = Len(txtfindtext)
ElseIf KeyCode = 38 Then
     KeyCode = 0
    If lvwCommon.SelectedItem.Index <> 1 Then lvwCommon.ListItems.Item(lvwCommon.SelectedItem.Index - 1).Selected = 1
    lvwCommon.ListItems.Item(lvwCommon.SelectedItem.Index).EnsureVisible
    txtfindtext = lvwCommon.SelectedItem
    txtfindtext.SelLength = Len(txtfindtext)
ElseIf KeyCode = vbKeyPageDown Then
       KeyCode = 0
       If lvwCommon.SelectedItem.Index + 17 >= lvwCommon.ListItems.Count Then
          lvwCommon.ListItems.Item(lvwCommon.ListItems.Count).Selected = 1
          If lvwCommon.SelectedItem.Index + 17 >= lvwCommon.ListItems.Count Then lvwCommon.ListItems.Item(lvwCommon.ListItems.Count).EnsureVisible Else lvwCommon.ListItems.Item(lvwCommon.SelectedItem.Index).EnsureVisible
       Else
         lvwCommon.ListItems.Item(lvwCommon.SelectedItem.Index + 17).Selected = 1
         If lvwCommon.SelectedItem.Index + 17 >= lvwCommon.ListItems.Count Then lvwCommon.ListItems.Item(lvwCommon.ListItems.Count).EnsureVisible Else lvwCommon.ListItems.Item(lvwCommon.SelectedItem.Index).EnsureVisible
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
        txtfindtext.Text = lvwCommon.SelectedItem.Text
        strSelName = lvwCommon.SelectedItem.SubItems(1)
        strSelCode = Mid(lvwCommon.SelectedItem.Key, 4)
        'strSelNameCol2 = lvwCommon.SelectedItem.SubItems(1)
        Unload Me
   End If
End If
End Sub

'Procedures Division
'For adding data into the Listview
Public Sub dolvwcommonadd(strSql As String, frmCaption As String, colHead2 As String, Optional strDefault As String, Optional filter As Integer)
Dim lstcolHead As ColumnHeader
Dim lstItmAdd As ListItem
Dim iLoop As Integer
Dim flt As Integer
flt = 1 '' default value to be used
If Not IsMissing(filter) Then flt = filter

strSelName = ""
strSelCode = ""
domsgclear
Call doSqlSelect(strSql, adrsCommon)
If adrsCommon.RecordCount > 0 Then
   adrsCommon.MoveFirst
   'adrsCommon.filter = adrsCommon(1).Name & " = '" & strDefault & "'"
   adrsCommon.filter = adrsCommon(flt).Name & " = '" & strDefault & "'"
   If adrsCommon.RecordCount = 1 Then
      strSelName = adrsCommon(1)
      strSelCode = adrsCommon(0)
      Set adrsCommon = Nothing
      Unload Me
      Exit Sub
   Else
      adrsCommon.filter = ""
   End If
   
    Me.Caption = IIf(frmCaption <> "", frmCaption, "List Of Values")
    With lvwCommon
         .ListItems.Clear
         .ColumnHeaders.Clear
         Set lstcolHead = .ColumnHeaders.Add(1, , frmCaption)
         Set lstcolHead = .ColumnHeaders.Add(2, , colHead2)
         If adrsCommon.RecordCount > 0 Then
            adrsCommon.MoveFirst
            .ColumnHeaders.Item(1).Width = adrsCommon.Fields(0).ActualSize * 100
            .ColumnHeaders.Item(2).Width = (.Width - .ColumnHeaders.Item(1).Width) - 300
            While Not adrsCommon.EOF
                  Set lstItmAdd = .ListItems.Add(, "Key" & Trim(adrsCommon.Fields(2)), Trim(adrsCommon.Fields(0)))
                  lstItmAdd.SubItems(1) = Trim(adrsCommon.Fields(1))
                  adrsCommon.MoveNext
            Wend
         Else
               Unload Me
         End If
         Set lstItmAdd = Nothing
    End With
    If strDefault <> "" Then
       txtfindtext = strDefault
    End If
    Set lstItmAdd = Nothing
    Set lstcolHead = Nothing
    Me.Show 1
Else
   Call doMsgDisplay("ASSL2007")
   glblintLovStatus = -1
   Unload Me
End If
End Sub
Private Sub doUnload()
Unload Me
End Sub
Private Sub doDatamovetotxtbox()
txtfindtext.Text = lvwCommon.SelectedItem.Text
strSelName = lvwCommon.SelectedItem
strSelCode = Mid(lvwCommon.SelectedItem.Key, 4)
End Sub

'Public Sub dolvwcommonadd(strSql As String, frmCaption As String, colHead2 As String, Optional strDefault As String, Optional filterIndex As String)
'If adrsCommon.recordcount > 0 Then
'   adrsCommon.MoveFirst
'    If (filterIndex <> "") Then
'        flt = CInt(filterIndex)
'    Else
'        flt = 1
'   End If
'
'   adrsCommon.Filter = adrsCommon(flt).Name & " = '" & strDefault & "'"
'
'
