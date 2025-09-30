Attribute VB_Name = "Example"
Sub createGroupSample()
  Set store = ThisWorkbook.TabGroups.GetGroupStore()
  groupID = ThisWorkbook.TabGroups.CreateGroup("Hello")
  Call ThisWorkbook.TabGroups.AddSheetToGroup(store, groupID, sheets("MySheet1"))
  Call ThisWorkbook.TabGroups.AddSheetToGroup(store, groupID, sheets("MySheet2"))
End Sub


Sub DemoCreateGroup()
  Const iNumSheets As Long = 3
  
  Dim c As New Collection
  For i = 1 To iNumSheets
    c.Add ThisWorkbook.sheets.Add()
  Next
  
  Set store = ThisWorkbook.TabGroups.GetGroupStore()
  groupID = ThisWorkbook.TabGroups.CreateGroup("Demo")
  For Each sh In c
    Call ThisWorkbook.TabGroups.AddSheetToGroup(store, groupID, sh)
  Next
End Sub
