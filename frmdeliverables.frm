VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmdeliverables 
   Caption         =   "Form1"
   ClientHeight    =   9540
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   18525
   LinkTopic       =   "Form1"
   ScaleHeight     =   9540
   ScaleWidth      =   18525
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.CommandButton cmd_ok 
      Caption         =   "OK"
      Height          =   375
      Left            =   5640
      TabIndex        =   1
      Top             =   8040
      Width           =   1215
   End
   Begin MSComctlLib.ListView lstvwdelivarables 
      Height          =   7815
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12975
      _ExtentX        =   22886
      _ExtentY        =   13785
      View            =   2
      MultiSelect     =   -1  'True
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      Checkboxes      =   -1  'True
      FlatScrollBar   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483624
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   3
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "Deliverable Name"
         Object.Width           =   14111
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Text            =   "DeliverCode"
         Object.Width           =   0
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   2
         Text            =   "Deliverables"
         Object.Width           =   0
      EndProperty
   End
End
Attribute VB_Name = "frmdeliverables"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmd_ok_Click()
chkflag = 0
    For i = 1 To lstvwdelivarables.ListItems.count
        If lstvwdelivarables.ListItems(i).Checked = True Then
        chkflag = 1
        End If
        'lstvwdelivarables.ListItems(i).SubItems(1) = adrsdeliver!Deliver_code

         'lstvwdelivarables.ListItems(i).SubItems(1)
          'strsql = "insert into tbl_deliverupd(t_contractno,Deliver_code) values('" & txtAmcContractNumber & "','" & lstvwdelivarables.ListItems(i).SubItems(1) & "')"
          'Call doSqlInsert(strsql)
       ' End If
       Next
      If chkflag = 0 Then
      MsgBox "Please Enter Deliverables"
      lstvwdelivarables.SetFocus
      Exit Sub
      Else
    '  Dim i  As Integer
    Dim deliverbls As String
    deliverbls = ""

    For i = 1 To lstvwdelivarables.ListItems.count
If lstvwdelivarables.ListItems(i).Checked = True Then
''MsgBox lstvwdelivarables.ListItems(i)
''lstvwdelivarables.ListItems(i).SubItems(1)
'
'       strsql = "insert into tbl_deliverupd(t_contractno,Deliver_code) values('" & txtAmcContractNumber & "','" & lstvwdelivarables.ListItems(i).SubItems(1) & "')"
'       Call doSqlInsert(strsql)
       deliverbls = deliverbls & "," & lstvwdelivarables.ListItems(i).SubItems(2)
End If
Next

 deliverbls = Right(deliverbls, Len(deliverbls) - 1)

      End If
      
frmAMC.txt_delivbls = deliverbls
Me.Hide
End Sub

Private Sub Form_Load()
    'Call doFormSettings(Me)

'Start
''========cmdok======
'chkflag = 0
'    For i = 1 To lstvwdelivarables.ListItems.count
'        If lstvwdelivarables.ListItems(i).Checked = True Then
'        chkflag = 1
'        End If
'        'lstvwdelivarables.ListItems(i).SubItems(1) = adrsdeliver!Deliver_code
'
'         'lstvwdelivarables.ListItems(i).SubItems(1)
'          'strsql = "insert into tbl_deliverupd(t_contractno,Deliver_code) values('" & txtAmcContractNumber & "','" & lstvwdelivarables.ListItems(i).SubItems(1) & "')"
'          'Call doSqlInsert(strsql)
'       ' End If
'       Next
'      If chkflag = 0 Then
'      MsgBox "Please Enter Deliverables"
'      lstvwdelivarables.SetFocus
'      Exit Sub
'      End If
''==dodbinsert============
'
'Dim i  As Integer
'    Dim deliverbls As String
'    deliverbls = ""
'     strsql = " Delete From tbl_deliverupd Where t_contractno ='" & frmAMC.txtAmcContractNumber & "'"
'       Call doSqlDelete(strsql)
'    For i = 1 To lstvwdelivarables.ListItems.count
'If lstvwdelivarables.ListItems(i).Checked = True Then
''MsgBox lstvwdelivarables.ListItems(i)
''lstvwdelivarables.ListItems(i).SubItems(1)
'
'       strsql = "insert into tbl_deliverupd(t_contractno,Deliver_code) values('" & txtAmcContractNumber & "','" & lstvwdelivarables.ListItems(i).SubItems(1) & "')"
'       Call doSqlInsert(strsql)
'
'       deliverbls = deliverbls & "," & lstvwdelivarables.ListItems(i).SubItems(2)
'End If
'Next
'
' deliverbls = Right(deliverbls, Len(deliverbls) - 1)
'
'
''================
'
'
''end


'

  Call doSelDeliverables
If Len(Trim(frmAMC.txtAmcContractNumber)) > 0 Then
Dim adrsdeliver As New ADODB.Recordset
Dim i  As Integer
 'strConNo = lvwAmc.SelectedItem.SubItems(4)
     strsql = " select * From tbl_deliverupd Where t_contractno ='" & frmAMC.txtAmcContractNumber & "'"
       Call doSqlSelect(strsql, adrsdeliver)
       If adrsdeliver.RecordCount > 0 Then
             lstvwdelivarables.Refresh
        adrsdeliver.MoveFirst
       End If
       For i = 1 To lstvwdelivarables.ListItems.count
       lstvwdelivarables.ListItems(i).Checked = False
       Next i
       Do While Not adrsdeliver.EOF

        For i = 1 To lstvwdelivarables.ListItems.count
        'MsgBox adrsdeliver!Deliver_code
        'lstvwdelivarables.ListItems(i).Checked = False
        If lstvwdelivarables.ListItems(i).SubItems(1) = adrsdeliver!Deliver_code Then
         lstvwdelivarables.ListItems(i).Checked = True
         'lstvwdelivarables.ListItems(i).SubItems(1)
          'strsql = "insert into tbl_deliverupd(t_contractno,Deliver_code) values('" & txtAmcContractNumber & "','" & lstvwdelivarables.ListItems(i).SubItems(1) & "')"
          'Call doSqlInsert(strsql)
        End If
       Next
       adrsdeliver.MoveNext
       Loop
  
  End If
End Sub
Private Function doSelDeliverables()
Dim adrsdeliver As New ADODB.Recordset
Dim lstItmAdd As ListItem
Dim strsql As String


    'strsql = " Select * from tbl_deliverable"
             '" c.T_DeptName  FROM tbl_Customer as a,tbl_CustArea as b,tbl_CustDept as c " & _
             '" Where  a.T_AreaCode = b.T_AreaCode  AND  a.T_DeptCode = c.T_DeptCode   "
   ' If Trim(txtSearch) <> "" Then strsql = strsql & " AND  T_CustName like '" & Trim(txtSearch) & "%' "
    'strsql = strsql & " Order By T_CustName "
      
    Call doSqlSelect("Select * from tbl_deliverables order by deliverable", adrsdeliver)
        
    If adrsdeliver.RecordCount > 0 Then
        adrsdeliver.MoveFirst
        With lstvwdelivarables
             .ListItems.Clear
             If adrsdeliver.RecordCount > 0 Then
                adrsdeliver.MoveFirst
                While Not adrsdeliver.EOF
                      Set lstItmAdd = .ListItems.Add(, , adrsdeliver("deliverable"))
                     ' If Not IsNull(adrsdeliver("delivercode")) Then lstItmAdd.SubItems(1) = adrsdeliver("deliverable")
                      If Not IsNull(adrsdeliver("delivercode")) Then lstItmAdd.SubItems(1) = adrsdeliver("delivercode")
                      If Not IsNull(adrsdeliver("deliverable")) Then lstItmAdd.SubItems(2) = adrsdeliver("deliverable")
'lstItmAdd.SubItems(1).Width = 200000
                      'If Not IsNull(adrsCommon("T_CustCode")) Then lstItmAdd.SubItems(3) = adrsCommon("T_CustCode")
                      'If Not IsNull(adrsCommon("T_DeptCode")) Then lstItmAdd.SubItems(4) = adrsCommon("T_DeptCode")
                      'If Not IsNull(adrsCommon("T_AreaCode")) Then lstItmAdd.SubItems(5) = adrsCommon("T_AreaCode")
                      
                      adrsdeliver.MoveNext
                Wend
             Else
                    Set adrsdeliver = Nothing
             End If
             Set lstItmAdd = Nothing
        End With
        
        Set lstItmAdd = Nothing
       
    Else
       Call doMsgDisplay("ASSL2007")
    End If
    Set adrsdeliver = Nothing
    
End Function


Public Function doseldeliverablesupd()
If Len(Trim(frmAMC.txtAmcContractNumber)) > 0 Then
Dim adrsdeliver As New ADODB.Recordset
Dim i  As Integer
 'strConNo = lvwAmc.SelectedItem.SubItems(4)
     strsql = " select * From tbl_deliverupd Where t_contractno ='" & frmAMC.txtAmcContractNumber & "'"
       Call doSqlSelect(strsql, adrsdeliver)
       If adrsdeliver.RecordCount > 0 Then
             lstvwdelivarables.Refresh
        adrsdeliver.MoveFirst
       End If
       For i = 1 To lstvwdelivarables.ListItems.count
       lstvwdelivarables.ListItems(i).Checked = False
       Next i
       Do While Not adrsdeliver.EOF

        For i = 1 To lstvwdelivarables.ListItems.count
        'MsgBox adrsdeliver!Deliver_code
        'lstvwdelivarables.ListItems(i).Checked = False
        If lstvwdelivarables.ListItems(i).SubItems(1) = adrsdeliver!Deliver_code Then
         lstvwdelivarables.ListItems(i).Checked = True
         'lstvwdelivarables.ListItems(i).SubItems(1)
          'strsql = "insert into tbl_deliverupd(t_contractno,Deliver_code) values('" & txtAmcContractNumber & "','" & lstvwdelivarables.ListItems(i).SubItems(1) & "')"
          'Call doSqlInsert(strsql)
        End If
       Next
       adrsdeliver.MoveNext
       Loop
  
  End If

End Function

