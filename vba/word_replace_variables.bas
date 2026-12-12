Option Explicit

' Edit the placeholder/value pairs before running on a copy of the document.
Public Sub ReplaceTemplateVariables()
    ReplaceEverywhereInMainText "name", "К5"
    ReplaceEverywhereInMainText "ogrn", "12377**202750"
End Sub

Private Sub ReplaceEverywhereInMainText(ByVal placeholder As String, ByVal replacement As String)
    With ActiveDocument.Content.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .Text = placeholder
        .Replacement.Text = replacement
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = False
        .Execute Replace:=wdReplaceAll
    End With
End Sub
