# Tab groups with VBA

## TODO

Would be nice to make this an add-in, but at the moment this is just a VBA library that others can use to add tab groups to their projects.

## Usage

1. Import the library into your project
2. Add `Public TabGroups As New vbaTabGroups` to the `ThisWorkbook` object.

----

After this has been setup, close and reopen the workbook, then do the following:

```vb
'Obtain a `store` listobject
Set store = ThisWorkbook.TabGroups.GetGroupStore()

'Obtain the group's identifier, and create a `group` tab
groupID = ThisWorkbook.TabGroups.CreateGroup("Hello")

'Add individual sheets to the group
Call ThisWorkbook.TabGroups.AddSheetToGroup(store, groupID, sheets("MySheet1"))
Call ThisWorkbook.TabGroups.AddSheetToGroup(store, groupID, sheets("MySheet2"))
```

See the demo for a sample.

## How it works

Internally, a special worksheet is created with the name `G42fb8e8786f2479fb5be4cccaa7bc6` which keeps track of all the sheet relationships. Sheet relationships are stored by the code name of the parent, and the code name of the child. It should be noted that code names are used (i.e. `sheet.codename`) as these won't change when the user changes them, however if a Dev changes them, you will need to change these in the groups database yourself.

When the group tab is activated, the `app_SheetActivate` method is triggered. This checks the name, if it starts with `"(+)"` or `"(-)"`, it will treat it as a tab group, obtain the relevant tabs and then toggle the visibility of them. Simple!