Sub MergeAndKeepValues()
    Dim cell As Range
    Dim combined As String
    Dim target As Range
    
    If Selection.Count > 1 Then
        For Each cell In Selection
            If cell.Value <> "" Then
                combined = combined & cell.Value & vbLf
            End If
        Next cell
        combined = Left(combined, Len(combined) - 1)
        
        Set target = Selection.Cells(1, 1)
        target.Value = combined
        target.WrapText = True
        Selection.Merge
    End If
End Sub

