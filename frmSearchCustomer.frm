VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmSearchCustomer 
   Appearance      =   0  'Flat
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7080
   ClientLeft      =   120
   ClientTop       =   690
   ClientWidth     =   11775
   ControlBox      =   0   'False
   FillColor       =   &H00C0E0FF&
   FillStyle       =   0  'Solid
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
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   7080
   ScaleWidth      =   11775
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdClose 
      Caption         =   "Close"
      Height          =   285
      Left            =   10775
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   1080
      Width           =   1000
   End
   Begin VB.Frame fraCustomer 
      Appearance      =   0  'Flat
      Caption         =   "SEARCH"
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
      Height          =   930
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   11775
      Begin VB.OptionButton optCase 
         Caption         =   "Billing"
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
         Height          =   195
         Index           =   2
         Left            =   6720
         MaskColor       =   &H80000004&
         TabIndex        =   16
         Top             =   240
         Width           =   1815
      End
      Begin VB.OptionButton optCase 
         Caption         =   "AMC"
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
         Height          =   195
         Index           =   1
         Left            =   3960
         MaskColor       =   &H80000004&
         TabIndex        =   15
         Top             =   240
         Width           =   1815
      End
      Begin VB.OptionButton optCase 
         Caption         =   "Installation"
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
         Height          =   195
         Index           =   0
         Left            =   1200
         TabIndex        =   14
         Top             =   240
         Width           =   1815
      End
      Begin VB.TextBox txtCustomer 
         Appearance      =   0  'Flat
         Height          =   285
         Index           =   3
         Left            =   9030
         TabIndex        =   3
         Top             =   550
         Width           =   1425
      End
      Begin VB.CommandButton cmdGo 
         Caption         =   "Start"
         Height          =   285
         Index           =   0
         Left            =   10650
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   195
         Width           =   1000
      End
      Begin VB.CommandButton cmdGo 
         Caption         =   "Reset"
         Height          =   285
         Index           =   1
         Left            =   10650
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   550
         Width           =   1000
      End
      Begin VB.TextBox txtCustomer 
         Appearance      =   0  'Flat
         Height          =   285
         Index           =   2
         Left            =   6780
         TabIndex        =   2
         Top             =   550
         Width           =   1425
      End
      Begin VB.TextBox txtCustomer 
         Appearance      =   0  'Flat
         Height          =   285
         Index           =   1
         Left            =   4050
         TabIndex        =   1
         Top             =   550
         Width           =   1425
      End
      Begin VB.TextBox txtCustomer 
         Appearance      =   0  'Flat
         Height          =   285
         Index           =   0
         Left            =   1200
         TabIndex        =   0
         Top             =   550
         Width           =   1815
      End
      Begin VB.Label lblClose 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "X"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   180
         Left            =   11630
         TabIndex        =   13
         Top             =   0
         Width           =   120
      End
      Begin VB.Label lblCutomer 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PRA No"
         Height          =   195
         Index           =   7
         Left            =   8310
         TabIndex        =   12
         Top             =   595
         Width           =   630
      End
      Begin VB.Label lblCutomer 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Contract No"
         Height          =   195
         Index           =   6
         Left            =   5625
         TabIndex        =   11
         Top             =   595
         Width           =   1020
      End
      Begin VB.Label lblCutomer 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "I Note No"
         Height          =   195
         Index           =   5
         Left            =   3090
         TabIndex        =   10
         Top             =   595
         Width           =   810
      End
      Begin VB.Label lblCutomer 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cust Name"
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   9
         Top             =   595
         Width           =   945
      End
   End
   Begin MSComctlLib.ListView lvwCustomer 
      Height          =   5520
      Left            =   120
      TabIndex        =   6
      Top             =   1440
      Width           =   11655
      _ExtentX        =   20558
      _ExtentY        =   9737
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   15466495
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
      NumItems        =   8
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Object.Width           =   1605
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Object.Width           =   1985
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   2
         Object.Width           =   4145
      EndProperty
      BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   3
         Object.Width           =   4136
      EndProperty
      BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   4
         Object.Width           =   3977
      EndProperty
      BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   5
         Object.Width           =   38100
      EndProperty
      BeginProperty ColumnHeader(7) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   6
         Object.Width           =   38100
      EndProperty
      BeginProperty ColumnHeader(8) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   7
         Object.Width           =   38100
      EndProperty
   End
End
Attribute VB_Name = "frmSearchCustomer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Program for Customer Search
'Date Created  :    10-Jan-2003
'Programmer    :    Joseph John

Option Explicit
Public strOtherform As String    ' For assigning the name of the calling Form
Public strCondtn As String       ' For fetching query

Private Sub cmdClose_Click()
     Call dofrmPosition(Me, 70)
End Sub

Private Sub cmdGo_Click(Index As Integer)

Select Case Index
    
       Case 0
             
            If optCase(0).Value = True Then
               Call doSelectInstallation
            ElseIf optCase(1).Value = True Then
               Call doSelectContract
            ElseIf optCase(2).Value = True Then
               Call doSelectBill
            End If
             
       Case 1
            Call doCleartext
     
End Select
End Sub

Private Function doSelectBill()
Dim adrsIns As New ADODB.Recordset
Dim lstItem As ListItem
Dim strsql As String
 
    If Trim(txtCustomer(0)) = "" And Trim(txtCustomer(3)) = "" Then
       txtCustomer(0).SetFocus
       Exit Function
    End If
 
             
   strsql = " Select a.T_PraNo,a.D_Pradate,a.T_ChequeNo,a.D_Chequedate,a.T_Bank," & _
            " a.T_Praamount,b.T_CustName,c.T_DeptName,d.T_AreaName From pra_header as a," & _
            "  tbl_CustName as b, tbl_CustDept as c,tbl_CustArea as d   Where " & _
            " a.T_CustCode = b.T_CustCode  AND a.T_DeptCode = c.T_DeptCode  AND  " & _
            " a.T_AreaCode = d.T_AreaCode  "
    
   If Trim(txtCustomer(0)) <> "" Then
       strsql = strsql & " And b.T_CustName like '" & Trim(txtCustomer(0)) & "%' "
   End If
             
   If Trim(txtCustomer(3)) <> "" Then
      strsql = strsql & " And a.T_PraNo like '" & Trim(txtCustomer(3)) & "%' "
   End If
   
   strsql = strsql & " Order By b.T_CustName"
                       
    
Call doSqlSelect(strsql, adrsIns)

lvwCustomer.ListItems.Clear
If adrsIns.RecordCount > 0 Then
   adrsIns.MoveFirst
   Do Until adrsIns.EOF
      With lvwCustomer
           Set lstItem = .ListItems.Add(, , adrsIns("T_PraNo"))
           If Not IsNull(adrsIns("D_Pradate")) Then lstItem.SubItems(1) = Format(adrsIns("D_Pradate"), "dd-MMM-yy")
           If Not IsNull(adrsIns("T_CustName")) Then lstItem.SubItems(2) = adrsIns("T_CustName")
           If Not IsNull(adrsIns("T_AreaName")) Then lstItem.SubItems(3) = adrsIns("T_AreaName")
           If Not IsNull(adrsIns("T_DeptName")) Then lstItem.SubItems(4) = adrsIns("T_DeptName")
           If Not IsNull(adrsIns("T_Praamount")) Then lstItem.SubItems(5) = adrsIns("T_Praamount")
           If Not IsNull(adrsIns("T_ChequeNo")) Then lstItem.SubItems(6) = adrsIns("T_ChequeNo")
           If Not IsNull(adrsIns("D_Chequedate")) Then lstItem.SubItems(7) = Format(adrsIns("D_Chequedate"), "dd-MMM-yy")
           If Not IsNull(adrsIns("T_Bank")) Then lstItem.SubItems(8) = adrsIns("T_Bank")
                      
           adrsIns.MoveNext
      End With
      Call dofrmPosition(Me, 480)
   Loop
Else
   Call doMsgDisplay("ASSL2006")
End If
Set adrsIns = Nothing
Set lstItem = Nothing
End Function


Private Function doSelectContract()
Dim adrsIns As New ADODB.Recordset
Dim lstItem As ListItem
Dim strsql As String
 
    If Trim(txtCustomer(0)) = "" And Trim(txtCustomer(2)) = "" Then
       txtCustomer(0).SetFocus
       Exit Function
    End If
 
 
     strsql = " Select a.T_AMCContractNumber,a.D_AMCContractDate,a.T_CustCode,a.T_AreaCode, " & _
            " a.N_AMCContractValue,a.D_AMCStartDate,a.D_AMCExpiryDate,a.N_BillType,b.T_CustName,c.T_DeptName,d.T_AreaName  " & _
            " FROM Tbl_Amc_Header as a, tbl_CustName as b, tbl_CustDept as c,tbl_CustArea as d  " & _
            " WHERE  a.T_CustCode = b.T_CustCode  AND a.T_DeptCode = c.T_DeptCode  AND  " & _
            " a.T_AreaCode = d.T_AreaCode  "
            
    If Trim(txtCustomer(0)) <> "" Then
       strsql = strsql & " And b.T_CustName like '" & Trim(txtCustomer(0)) & "%' "
    End If
             
    If Trim(txtCustomer(2)) <> "" Then
       strsql = strsql & " And a.T_AMCContractNumber like '" & Trim(txtCustomer(2)) & "%' "
    End If
   
    strsql = strsql & " Order By b.T_CustName"

Call doSqlSelect(strsql, adrsIns)

lvwCustomer.ListItems.Clear
If adrsIns.RecordCount > 0 Then
   adrsIns.MoveFirst
   Do Until adrsIns.EOF
      With lvwCustomer
           Set lstItem = .ListItems.Add(, , adrsIns("T_AMCContractNumber"))
           If Not IsNull(adrsIns("D_AMCContractDate")) Then lstItem.SubItems(1) = Format(adrsIns("D_AMCContractDate"), "dd-MMM-yy")
           If Not IsNull(adrsIns("T_CustName")) Then lstItem.SubItems(2) = adrsIns("T_CustName")
           If Not IsNull(adrsIns("T_AreaName")) Then lstItem.SubItems(3) = adrsIns("T_AreaName")
           If Not IsNull(adrsIns("T_DeptName")) Then lstItem.SubItems(4) = adrsIns("T_DeptName")
           If Not IsNull(adrsIns("D_AMCStartDate")) Then lstItem.SubItems(5) = Format(adrsIns("D_AMCStartDate"), "dd-MMM-yy")
           If Not IsNull(adrsIns("D_AMCExpiryDate")) Then lstItem.SubItems(6) = Format(adrsIns("D_AMCExpiryDate"), "dd-MMM-yy")
           If Not IsNull(adrsIns("N_BillType")) Then lstItem.SubItems(7) = adrsIns("N_BillType")
           If Not IsNull(adrsIns("N_AMCContractValue")) Then lstItem.SubItems(8) = adrsIns("N_AMCContractValue")
                      
           adrsIns.MoveNext
      End With
      Call dofrmPosition(Me, 480)
   Loop
Else
   Call doMsgDisplay("ASSL2006")
End If
Set adrsIns = Nothing
Set lstItem = Nothing
End Function



Private Function doSelectInstallation()
Dim adrsIns As New ADODB.Recordset
Dim lstItem As ListItem
Dim strsql As String
 
    If Trim(txtCustomer(0)) = "" And Trim(txtCustomer(1)) = "" Then
       txtCustomer(0).SetFocus
       Exit Function
    End If
 
 
    strsql = " Select T_ICNo,D_InstallDate,T_Custname,T_AreaName,T_DeptName,T_OENO," & _
            " D_OEDate,T_BrOENo,D_BrOEDate From Tbl_installation Where T_sourceid is not null  "
 
    If Trim(txtCustomer(0)) <> "" Then
       strsql = strsql & " And T_CustName like '" & Trim(txtCustomer(0)) & "%' "
    End If
             
    If Trim(txtCustomer(1)) <> "" Then
       strsql = strsql & " And T_ICNo like '" & Trim(txtCustomer(1)) & "%' "
    End If
   
    strsql = strsql & " Order By T_CustName"

Call doSqlSelect(strsql, adrsIns)

lvwCustomer.ListItems.Clear
If adrsIns.RecordCount > 0 Then
   adrsIns.MoveFirst
   Do Until adrsIns.EOF
      With lvwCustomer
           Set lstItem = .ListItems.Add(, , adrsIns("T_ICNo"))
           If Not IsNull(adrsIns("D_InstallDate")) Then lstItem.SubItems(1) = Format(adrsIns("D_InstallDate"), "dd-MMM-yy")
           If Not IsNull(adrsIns("T_CustName")) Then lstItem.SubItems(2) = adrsIns("T_CustName")
           If Not IsNull(adrsIns("T_AreaName")) Then lstItem.SubItems(3) = adrsIns("T_AreaName")
           If Not IsNull(adrsIns("T_DeptName")) Then lstItem.SubItems(4) = adrsIns("T_DeptName")
           If Not IsNull(adrsIns("T_ICNo")) Then lstItem.SubItems(5) = adrsIns("T_OENO")
           If Not IsNull(adrsIns("D_InstallDate")) Then lstItem.SubItems(6) = Format(adrsIns("D_OEDate"), "dd-MMM-yy")
           If Not IsNull(adrsIns("T_BrOENo")) Then lstItem.SubItems(7) = adrsIns("T_BrOENo")
           If Not IsNull(adrsIns("D_BrOEDate")) Then lstItem.SubItems(8) = Format(adrsIns("D_BrOEDate"), "dd-MMM-yy")
                      
           adrsIns.MoveNext
      End With
   Loop
   Call dofrmPosition(Me, 480)
Else
   Call doMsgDisplay("ASSL2006")
End If
Set adrsIns = Nothing
Set lstItem = Nothing
End Function

Private Function doAssignInsHeader()
Dim lstcolHead As ColumnHeader
Dim lstItmAdd As ListItem
With lvwCustomer
         .ListItems.Clear
         .ColumnHeaders.Clear
         Set lstcolHead = .ColumnHeaders.Add(1, , "InstNo")
         .ColumnHeaders.Item(1).Width = 800
         
         Set lstcolHead = .ColumnHeaders.Add(2, , "Date")
         .ColumnHeaders.Item(2).Width = 1150
         
         Set lstcolHead = .ColumnHeaders.Add(3, , "Customer Name")
         .ColumnHeaders.Item(3).Width = 2150
         
         Set lstcolHead = .ColumnHeaders.Add(4, , "Customer Area")
         .ColumnHeaders.Item(4).Width = 1500
         
         Set lstcolHead = .ColumnHeaders.Add(5, , "Customer Dept")
         .ColumnHeaders.Item(5).Width = 1500
         
         Set lstcolHead = .ColumnHeaders.Add(6, , "OE No")
         .ColumnHeaders.Item(6).Width = 1000
         
         Set lstcolHead = .ColumnHeaders.Add(7, , "OE Date")
         .ColumnHeaders.Item(7).Width = 1150
         
         Set lstcolHead = .ColumnHeaders.Add(8, , "Br OE No")
         .ColumnHeaders.Item(8).Width = 1000
         
         Set lstcolHead = .ColumnHeaders.Add(9, , "Br OE Date")
         .ColumnHeaders.Item(9).Width = 1150
         
End With
End Function

Private Function doAssignAmcHeader()
Dim lstcolHead As ColumnHeader
Dim lstItmAdd As ListItem
With lvwCustomer
         .ListItems.Clear
         .ColumnHeaders.Clear
         Set lstcolHead = .ColumnHeaders.Add(1, , "Con No")
         .ColumnHeaders.Item(1).Width = 850
         
         Set lstcolHead = .ColumnHeaders.Add(2, , "Date")
         .ColumnHeaders.Item(2).Width = 1150
         
         Set lstcolHead = .ColumnHeaders.Add(3, , "Customer Name")
         .ColumnHeaders.Item(3).Width = 2350
         
         Set lstcolHead = .ColumnHeaders.Add(4, , "Customer Area")
         .ColumnHeaders.Item(4).Width = 1500
         
         Set lstcolHead = .ColumnHeaders.Add(5, , "Customer Dept")
         .ColumnHeaders.Item(5).Width = 1550
         
         Set lstcolHead = .ColumnHeaders.Add(6, , "St Date")
         .ColumnHeaders.Item(6).Width = 1150
         
         Set lstcolHead = .ColumnHeaders.Add(7, , "End Date")
         .ColumnHeaders.Item(7).Width = 1150
         
         Set lstcolHead = .ColumnHeaders.Add(8, , "Type")
         .ColumnHeaders.Item(8).Width = 600
         
         Set lstcolHead = .ColumnHeaders.Add(9, , "Con Value")
         .ColumnHeaders.Item(9).Width = 1100
         
End With
End Function

Private Function doAssignBillHeader()
Dim lstcolHead As ColumnHeader
Dim lstItmAdd As ListItem
With lvwCustomer
         .ListItems.Clear
         .ColumnHeaders.Clear
         Set lstcolHead = .ColumnHeaders.Add(1, , "PRA No")
         .ColumnHeaders.Item(1).Width = 850
         
         Set lstcolHead = .ColumnHeaders.Add(2, , "Date")
         .ColumnHeaders.Item(2).Width = 1100
         
         Set lstcolHead = .ColumnHeaders.Add(3, , "Customer Name")
         .ColumnHeaders.Item(3).Width = 2350
         
         Set lstcolHead = .ColumnHeaders.Add(4, , "Customer Area")
         .ColumnHeaders.Item(4).Width = 1500
         
         Set lstcolHead = .ColumnHeaders.Add(5, , "Customer Dept")
         .ColumnHeaders.Item(5).Width = 1500
         
         Set lstcolHead = .ColumnHeaders.Add(6, , "Amount")
         .ColumnHeaders.Item(6).Width = 1000
         
         Set lstcolHead = .ColumnHeaders.Add(7, , "Cheque No")
         .ColumnHeaders.Item(7).Width = 1150
         
         Set lstcolHead = .ColumnHeaders.Add(8, , "Date")
         .ColumnHeaders.Item(8).Width = 1000
         
         Set lstcolHead = .ColumnHeaders.Add(9, , "Bank")
         .ColumnHeaders.Item(9).Width = 1100
         
End With
End Function

Private Function doCleartext()
    txtCustomer(0) = ""
    txtCustomer(1) = ""
    txtCustomer(2) = ""
    txtCustomer(3) = ""
End Function

Private Sub Form_Load()
    Call doFormSettings(Me)
    Call dofrmPosition(Me, 70)
    optCase(0).Value = True
End Sub

Private Sub lblClose_Click()
Unload Me
Exit Sub
End Sub

Public Sub dofrmPosition(ByVal frmParam As Form, lngHeight As Long)
Dim lngTmp As Long
Dim lngLeft As Long
Dim lngTop As Long
Dim lngWidth As Long

lngLeft = 5
lngTop = frmToolTop.ScaleHeight + 8
'lngWidth = 677
lngWidth = 795

Load frmParam
frmParam.BorderStyle = vbFixedDialog
lngTmp = SetWindowPos(frmParam.hwnd, HWND_TOP, lngLeft, lngTop, lngWidth, lngHeight, SWP_SHOWWINDOW)
lngTmp = SetParent(frmParam.hwnd, mdifrmCSMS.hwnd)
Set frmParam = Nothing
End Sub

Private Sub lvwCustomer_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
   lvwCustomer.SortKey = ColumnHeader.Index - 1
   lvwCustomer.Sorted = True
End Sub

Private Sub optCase_Click(Index As Integer)
Select Case Index
       Case 0
            txtCustomer(2) = ""
            txtCustomer(3) = ""
            doAssignInsHeader
     
       Case 1
            txtCustomer(1) = ""
            txtCustomer(3) = ""
            Call doAssignAmcHeader
            
       Case 2
            txtCustomer(1) = ""
            txtCustomer(2) = ""
            Call doAssignBillHeader
End Select
End Sub

Private Sub txtCustomer_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        Call cmdGo_Click(0)
    End If
    Call doCtrlKdn(KeyCode, Shift)
End Sub

Private Sub txtCustomer_KeyPress(Index As Integer, KeyAscii As Integer)
  Select Case Index
         Case 1
              If optCase(1).Value = True Then KeyAscii = 0
              If optCase(2).Value = True Then KeyAscii = 0
         Case 2
              If optCase(0).Value = True Then KeyAscii = 0
              If optCase(2).Value = True Then KeyAscii = 0
         Case 3
              If optCase(0).Value = True Then KeyAscii = 0
              If optCase(1).Value = True Then KeyAscii = 0
  End Select
End Sub
