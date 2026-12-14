Attribute VB_Name = "Module1"
Sub RemoveDuplicateRows()
    Dim ws As Worksheet
    Dim rng As Range
    Dim data As Variant
    Dim dict As Object
    Dim dupRows() As Long
    Dim r As Long, c As Long, i As Long
    Dim key As String
    Dim rowsBefore As Long, removed As Long

    On Error GoTo CleanUp

    Set ws = ThisWorkbook.Worksheets("Cleaned_Data")
    Set rng = ws.Range("A1").CurrentRegion
    data = rng.Value
    rowsBefore = UBound(data, 1) - 1

    If MsgBox("Remove exact duplicate rows from Cleaned_Data?" & vbNewLine & _
              "Rows now: " & rowsBefore, vbYesNo + vbQuestion, "Remove Duplicates") = vbNo Then
        Exit Sub
    End If

    Set dict = CreateObject("Scripting.Dictionary")
    ReDim dupRows(1 To UBound(data, 1))

    ' Find duplicate rows (same value in every column)
    For r = 2 To UBound(data, 1)
        key = ""
        For c = 1 To UBound(data, 2)
            key = key & CStr(data(r, c)) & "|"
        Next c

        If dict.Exists(key) Then
            removed = removed + 1
            dupRows(removed) = r
        Else
            dict.Add key, 1
        End If
    Next r

    ' Delete from the bottom up so row numbers stay correct
    Application.ScreenUpdating = False
    For i = removed To 1 Step -1
        ws.Rows(dupRows(i)).Delete
    Next i

CleanUp:
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbExclamation, "Macro stopped"
        Exit Sub
    End If

    MsgBox "Rows before: " & rowsBefore & vbNewLine & _
           "Rows after: " & (rowsBefore - removed) & vbNewLine & _
           "Duplicates removed: " & removed, vbInformation, "Done"
End Sub

