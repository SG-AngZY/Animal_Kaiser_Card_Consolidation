Sub InsertAnimalImagesExactFit()

    Dim ws As Worksheet
    Dim startCell As Range
    Dim currentCell As Range
    Dim img As Shape
    Dim fso As Object
    Dim folder As Object
    Dim file As Object
    Dim folderPath As String
    Dim rowIndex As Long
    Dim cardHeight As Double
    Dim col As Range

    ' =========================================================
    ' CONFIGURATION
    ' =========================================================
    folderPath = "C:\Users\SGAng\Desktop\Animal Kaiser JPEG Files\V4\Animal"
    Set startCell = ActiveSheet.Range("B3")
    
    ' Set desired card height in points
    cardHeight = 140
    ' =========================================================

    Set ws = ActiveSheet
    Set fso = CreateObject("Scripting.FileSystemObject")

    If Not fso.FolderExists(folderPath) Then
        MsgBox "Folder not found: " & folderPath, vbCritical
        Exit Sub
    End If

    Set folder = fso.GetFolder(folderPath)
    Set col = ws.Columns(startCell.Column)
    rowIndex = 0

    Application.ScreenUpdating = False

    For Each file In folder.Files
        If LCase(fso.GetExtensionName(file.Name)) = "jpg" _
        Or LCase(fso.GetExtensionName(file.Name)) = "jpeg" _
        Or LCase(fso.GetExtensionName(file.Name)) = "png" Then

            Set currentCell = startCell.Offset(rowIndex, 0)
            
            ' 1. Set row height to exact card height (no top/bottom padding)
            currentCell.RowHeight = cardHeight

            ' 2. Insert image at top-left corner of the cell
            Set img = ws.Shapes.AddPicture(file.Path, msoFalse, msoTrue, _
                currentCell.Left, currentCell.Top, -1, -1)

            ' 3. Scale height to match row height
            img.LockAspectRatio = msoTrue
            img.Height = cardHeight

            ' 4. Match Column B width precisely to card width
            Do While col.Width < img.Width
                col.ColumnWidth = col.ColumnWidth + 0.1
            Loop
            Do While col.Width > img.Width + 0.5
                col.ColumnWidth = col.ColumnWidth - 0.1
            Loop

            ' 5. Snap flush to top-left cell corner
            img.Left = currentCell.Left
            img.Top = currentCell.Top

            ' 6. Bind image to cell movement/resizing
            img.Placement = xlMoveAndSize
            
            rowIndex = rowIndex + 1
        End If
    Next file

    Application.ScreenUpdating = True
    MsgBox rowIndex & " cards inserted flush with zero gaps.", vbInformation

End Sub

