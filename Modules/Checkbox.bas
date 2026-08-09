Sub InsertRightAlignedCheckboxes()
    Dim ws As Worksheet
    Dim cell As Range
    Dim chkBox As Excel.CheckBox
    Dim targetRange As Range
    Dim leftPos As Double, topPos As Double
    Dim widthSize As Double, heightSize As Double
    Dim offset As Double
    
    Set ws = ActiveSheet
    Set targetRange = ws.Range("C3:C36")
    
    ' Slightly more left
    offset = 7 ' increased from 5 to nudge left
    
    For Each cell In targetRange
        ' Full height of the cell
        topPos = cell.Top
        heightSize = cell.Height
        
        ' Left edge slightly past halfway
        leftPos = cell.Left + (cell.Width / 2) - offset
        
        ' Width to reach the right edge exactly
        widthSize = cell.Left + cell.Width - leftPos
        
        ' Add checkbox
        Set chkBox = ws.CheckBoxes.Add(leftPos, topPos, widthSize, heightSize)
        chkBox.Caption = "" ' remove text
        
        ' Link to the cell
        chkBox.LinkedCell = cell.Address
        
        ' Move & size with cell
        chkBox.Placement = xlMoveAndSize
    Next cell
    
    MsgBox targetRange.Cells.Count & " right-aligned checkboxes inserted!"
End Sub