Sub autoaddpic()
If MsgBox("Delete all picture objects？", vbYesNo) = vbYes Then
Dim shp As Object
For Each shp In ActiveSheet.Shapes
        If shp.Type = msoPicture Then shp.Delete
    Next
        For Each im In ActiveSheet.Shapes
        im.Delete
Next
GoTo pic_insert
Else: GoTo pic_insert
pic_insert:
    Dim PicName As String
    Dim PicPath As String
    Dim FileFilter As String
    Dim i, j As Integer
    Dim count%
    Dim rownum, colnum As Integer
    rownum = ThisWorkbook.ActiveSheet.UsedRange.Rows.count + 1
    colnum = ThisWorkbook.ActiveSheet.UsedRange.Columns.count + 1
    PicPath = ThisWorkbook.Path & "\Pic\"
    FileFilter = ".jpg"
    For i = 1 To rownum Step 1
        For j = 1 To colnum Step 1
        ActiveSheet.Cells(i, j).Select
        PicName = ActiveSheet.Cells(i, j).Value & FileFilter
        Dim MyFile As Object
        Set MyFile = CreateObject("Scripting.FileSystemObject")
        If MyFile.FileExists(PicPath & PicName) = True Then
        ActiveSheet.Shapes.AddPicture(PicPath & PicName, msoFalse, msoTrue, ActiveCell.Left, ActiveCell.Top, -1, -1).Select
        count = count + 1
            Selection.ShapeRange.ScaleHeight 0.36, msoFalse, msoScaleFromTopLeft
            Selection.ShapeRange.IncrementLeft 3
            Selection.ShapeRange.IncrementTop 3
        End If
        Next j
    Next i
ActiveSheet.Cells(1, 1).Select
MsgBox ("Pictures insert complete!" & vbCrLf & "[" & count & "]" & "pictures inserted.")
End If
End Sub