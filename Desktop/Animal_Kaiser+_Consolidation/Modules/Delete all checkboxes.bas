Attribute VB_Name = "Module3"
Sub DeleteAllCheckboxes()
    Dim cb As Object
    For Each cb In ActiveSheet.CheckBoxes
        cb.Delete
    Next cb
End Sub
