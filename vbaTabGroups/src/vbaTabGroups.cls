VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "vbaTabGroups"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Private WithEvents app As Excel.Application
Attribute app.VB_VarHelpID = -1
Private Type TThis
  previousSheet As Worksheet
End Type
Private This As TThis

Private Sub app_SheetActivate(ByVal sh As Object)
  Dim shCodeName As String, VisibleValue As XlSheetVisibility
  Select Case True
    Case sh.Name Like "(+) *"
      shCodeName = sh.codeName
      VisibleValue = xlSheetVisible
      sh.Name = Replace(sh.Name, "(+)", "(-)")
    Case sh.Name Like "(-) *"
      shCodeName = sh.codeName
      VisibleValue = xlSheetVeryHidden
      sh.Name = Replace(sh.Name, "(-)", "(+)")
    Case Else
      Set This.previousSheet = sh
      Exit Sub
  End Select
  
  Dim target As Worksheet: Set target = sh
  
  Dim wsh As Worksheet
  For Each wsh In getGroupSheets(sh.Parent, shCodeName)
    wsh.Visible = VisibleValue
  Next
  
  On Error Resume Next
  If This.previousSheet.Visible = xlSheetVisible Then
    This.previousSheet.Activate
  Else
    'Find first ungrouped, visible sheet, and swap to that one
    For Each wsh In sh.Parent.Worksheets
      Select Case True
        Case wsh.Visible = xlSheetVeryHidden
        Case wsh.Visible = xlSheetHidden
        Case wsh.Name Like "(+) *"
        Case wsh.Name Like "(-) *"
        Case Else
          wsh.Activate
          Set This.previousSheet = wsh
          Exit Sub
      End Select
    Next
  End If
End Sub

'Obtain the tab group store for a particular workbook
'@param wb - the workbook to obtain the group store for
'@returns - The list object representing the tab group store
Public Function GetGroupStore(Optional ByVal wb As Workbook = Nothing) As ListObject
  Const GroupStoreName As String = "G42fb8e8786f2479fb5be4cccaa7bc6"
  If wb Is Nothing Then Set wb = ThisWorkbook
  Dim sh As Worksheet
  For Each sh In wb.Worksheets
    If sh.Name = GroupStoreName Then
      Set GetGroupStore = sh.ListObjects(GroupStoreName)
      Exit Function
    End If
  Next
  
  'No group found, create it
  Set sh = wb.Worksheets.Add()
  sh.Name = GroupStoreName
  sh.Range("A1").Value = "ParentTab"
  sh.Range("B1").Value = "ChildTab"
  Dim lo As ListObject: Set lo = sh.ListObjects.Add(xlSrcRange, sh.Range("A1:B2"), , xlYes)
  lo.Name = GroupStoreName
  sh.Visible = xlSheetVeryHidden
  
  Set GetGroupStore = lo
End Function

'Create a group from any number of worksheets
'@param wb - The workbook to add the group to
'@param groupName - The name of the worksheet group
'@returns - A group identifier
Public Function CreateGroup(ByVal groupName As String, Optional ByVal wb As Workbook = Nothing) As String
  If wb Is Nothing Then Set wb = ThisWorkbook
  Dim wsh As Worksheet: Set wsh = wb.Worksheets.Add()
  wsh.Name = "(-) " & groupName
  CreateGroup = wsh.codeName
End Function

'@param groupStore - The list object which defines the group store
'@param groupID - The code name of the group
'@param sheet - The sheet to add to the group
Public Sub AddSheetToGroup(ByVal groupStore As ListObject, ByVal groupID As String, ByVal sheet As Worksheet)
  groupStore.HeaderRowRange.Offset(groupStore.ListRows.Count + 1).Value = Array(groupID, sheet.codeName)
End Sub


'Find all sheets within a group
'@param wb - Workbook containing group
'@param groupID - group's id
'@returns - All sheets within the group specified
Private Function getGroupSheets(ByVal wb As Workbook, ByVal groupID As String) As Collection
  Dim store As ListObject: Set store = GetGroupStore(wb)
  Set getGroupSheets = New Collection
  If Not store.DataBodyRange Is Nothing Then
    Dim v: v = store.DataBodyRange.Value
    For i = 1 To UBound(v, 1)
      If v(i, 1) = groupID Then
        getGroupSheets.Add getSheetByCodeName(wb, v(i, 2))
      End If
    Next
  End If
End Function

'Find sheet by it's codename
'@param wb - workbook to find sheet within
'@param codeName - the code name of the sheet to find
'@returns - Worksheet found
Private Function getSheetByCodeName(ByVal wb As Workbook, ByVal codeName As String) As Worksheet
  Dim wsh As Worksheet
  For Each wsh In wb.Worksheets
    If wsh.codeName = codeName Then
      Set getSheetByCodeName = wsh
      Exit Function
    End If
  Next
End Function

Private Sub Class_Initialize()
  Set app = Application
  Set This.previousSheet = ActiveSheet
End Sub
