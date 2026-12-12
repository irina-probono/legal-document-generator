Option Explicit

' Windows Excel: creates an inventory in a new worksheet.
Public Sub FileList()
    Dim folder As String, ws As Worksheet, nextRow As Long, fso As Object
    With Application.FileDialog(4)
        .Title = "Select folder"
        If .Show <> -1 Then Exit Sub
        folder = .SelectedItems(1)
    End With
    Set ws = ActiveWorkbook.Worksheets.Add
    ws.Range("A1:E1").Value = Array("File name", "Path", "Size (bytes)", "Created", "Modified")
    ws.Range("A1:E1").Font.Bold = True
    Set fso = CreateObject("Scripting.FileSystemObject")
    nextRow = 2
    ListFilesInFolder fso.GetFolder(folder), ws, nextRow, True
    ws.Columns("A:E").AutoFit
    MsgBox "Files listed: " & (nextRow - 2), vbInformation
End Sub

Private Sub ListFilesInFolder(ByVal folder As Object, ByVal ws As Worksheet, ByRef nextRow As Long, ByVal includeSubfolders As Boolean)
    Dim item As Object, subfolder As Object
    For Each item In folder.Files
        If nextRow > ws.Rows.Count Then Err.Raise vbObjectError + 4, , "Worksheet row limit reached"
        ' Treat names and paths as text, even when they start with =, +, - or @.
        ws.Cells(nextRow, 1).NumberFormat = "@"
        ws.Cells(nextRow, 2).NumberFormat = "@"
        ws.Cells(nextRow, 1).Value = CStr(item.Name)
        ws.Cells(nextRow, 2).Value = CStr(item.Path)
        ws.Cells(nextRow, 3).Value = item.Size
        ws.Cells(nextRow, 4).Value = item.DateCreated
        ws.Cells(nextRow, 5).Value = item.DateLastModified
        nextRow = nextRow + 1
    Next item
    If includeSubfolders Then
        For Each subfolder In folder.SubFolders
            ListFilesInFolder subfolder, ws, nextRow, True
        Next subfolder
    End If
End Sub
