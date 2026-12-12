Option Explicit

' Word mail merge: connect the document to Excel before running the first
' or third macro. The interactive macro connects to the selected workbook.
Public Sub FastSaveAsFileName()
    MergeRows False, False
End Sub

Public Sub InteractiveMailMergeToIndDocx()
    MergeRows True, False
End Sub

Public Sub SeparateDocsToSeparateFolders()
    MergeRows False, True
End Sub

Private Sub MergeRows(ByVal interactive As Boolean, ByVal separateFolders As Boolean)
    Dim mainDoc As Document, resultDoc As Document
    Dim folder As String, source As String, sheet As String
    Dim first As Long, last As Long, i As Long, total As Long
    Dim fileName As String, folderName As String, target As String
    Dim answer As String
    Set mainDoc = ActiveDocument
    If interactive Then
        With Application.FileDialog(1) ' File picker
            .Title = "Select Excel data source"
            .Filters.Clear
            .Filters.Add "Excel workbooks", "*.xls;*.xlsx;*.xlsm;*.xlsb"
            If .Show <> -1 Then Exit Sub
            source = .SelectedItems(1)
        End With
        With Application.FileDialog(4) ' Folder picker
            .Title = "Select output folder"
            If .Show <> -1 Then Exit Sub
            folder = .SelectedItems(1)
        End With
        sheet = InputBox("Excel worksheet name:", "Worksheet", "Лист1")
        If sheet = "" Then Exit Sub
        mainDoc.MailMerge.OpenDataSource Name:=source, SQLStatement:="SELECT * FROM [" & sheet & "$]"
    Else
        folder = mainDoc.Path
        If folder = "" Then
            MsgBox "Save the template before running this macro.", vbExclamation
            Exit Sub
        End If
    End If
    With mainDoc.MailMerge
        total = .DataSource.RecordCount
        If total < 1 Then
            MsgBox "No records found, or record count is unavailable.", vbExclamation
            Exit Sub
        End If
        first = 1: last = total
        If interactive Then
            answer = InputBox("First record (1 to " & total & "):", "Record range", "1")
            If Not IsNumeric(answer) Then Exit Sub
            first = CLng(Val(answer))
            answer = InputBox("Last record (" & first & " to " & total & "):", "Record range", CStr(total))
            If Not IsNumeric(answer) Then Exit Sub
            last = CLng(Val(answer))
            If first < 1 Or last > total Or first > last Then
                MsgBox "Invalid record range.", vbExclamation
                Exit Sub
            End If
        End If
        .Destination = wdSendToNewDocument
        .SuppressBlankLines = True
        For i = first To last
            .DataSource.ActiveRecord = i
            .DataSource.FirstRecord = i
            .DataSource.LastRecord = i
            fileName = SafeComponent(.DataSource.DataFields("Название_файла").Value)
            target = folder
            If separateFolders Then
                folderName = SafeComponent(.DataSource.DataFields("Название_папки").Value)
                target = folder & Application.PathSeparator & folderName
                If Dir(target, vbDirectory) = "" Then MkDir target
            End If
            If LCase$(Right$(fileName, 5)) = ".docx" Then fileName = Left$(fileName, Len(fileName) - 5)
            If fileName = "" Then Err.Raise vbObjectError + 1, , "Empty file name"
            target = target & Application.PathSeparator & fileName & ".docx"
            If Dir(target) <> "" Then Err.Raise vbObjectError + 2, , "File already exists: " & target
            .Execute Pause:=False
            Set resultDoc = ActiveDocument
            resultDoc.SaveAs2 FileName:=target, FileFormat:=wdFormatXMLDocument
            resultDoc.Close SaveChanges:=False
        Next i
    End With
    MsgBox "Documents created: " & (last - first + 1), vbInformation
End Sub

Private Function SafeComponent(ByVal value As String) As String
    Dim bad As Variant, c As Variant, base As String
    value = Trim$(value)
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For Each c In bad
        value = Replace(value, CStr(c), "_")
    Next c
    Do While Len(value) > 0
        If Right$(value, 1) <> "." And Right$(value, 1) <> " " Then Exit Do
        value = Left$(value, Len(value) - 1)
    Loop
    If Len(value) = 0 Then Err.Raise vbObjectError + 3, , "Empty folder or file name"
    base = UCase$(Split(value, ".")(0))
    If base = "CON" Or base = "PRN" Or base = "AUX" Or base = "NUL" Or _
       base Like "COM[1-9]" Or base Like "LPT[1-9]" Then value = "_" & value
    SafeComponent = value
End Function
