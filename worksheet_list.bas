Attribute VB_Name = "WorkSheetList"
Sub ListAllSheetNames()
    Dim ws As Worksheet
    Dim newWs As Worksheet
    Dim i As Integer

    ' 1. Add a new worksheet at the end
    Set newWs = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))

    ' 2. Try to give it a meaningful name (if the name already exists, keep the default name)
    On Error Resume Next
    newWs.Name = "Sheet List"
    On Error GoTo 0

    ' 3. Optional: add a header in row 1
    'newWs.Cells(1, 1).Value = "Sheet Names"

    ' 4. List all sheet names, skipping the new list sheet itself
    i = 1
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name <> newWs.Name Then
            newWs.Cells(i, 1).Value = ws.Name
            i = i + 1
        End If
    Next ws

    ' 5. (Optional) Auto-fit the column width
    newWs.Columns(1).AutoFit

    ' 6. Activate the new sheet so the user sees it
    newWs.Activate
End Sub
