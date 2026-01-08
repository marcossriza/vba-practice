Attribute VB_Name = "Module3"
Sub Clean()
Attribute Clean.VB_ProcData.VB_Invoke_Func = "C\n14"
    Dim ws As Worksheet
    Dim startDate As Date
    Dim endDate As Date
    Dim currentDate As Date
    Dim rowIndex As Long
    Dim offDays As String
    Dim dayArr() As String
    Dim d As Variant
    Dim i As Long
    Dim lastRow As Long
    Dim valA As Variant, valD As Variant
    
    ' Use the active sheet
    Set ws = ActiveSheet
    
    ' Store first row values for A and D
    valA = ws.Range("A1").Value
    valD = ws.Range("D1").Value
    
    ' 1. Clear columns B, C, E, F, G
    ws.Range("B:C,E:E,F:G, A:A, D:D").ClearContents

    
    ' 2. Set fixed start and end dates
    startDate = DateSerial(2025, 10, 1)
    endDate = DateSerial(2025, 10, 15)
    
    ' 3. Fill dates in Column E
    rowIndex = 1
    For currentDate = startDate To endDate
        ws.Cells(rowIndex, "E").Value = currentDate
        rowIndex = rowIndex + 1
    Next currentDate
    
    ' 4. Format E as date
    ws.Range("E1:E" & rowIndex - 1).NumberFormat = "mm/dd/yyyy"
    
    ' 5. Format F and G as General
    ws.Range("F:G").NumberFormat = "General"
    
    ' 6. Ask for off/absent days (day numbers only)
    offDays = InputBox("Enter off/absent days (just day numbers, separated by spaces):", "Absent Days", "16 18 23")
    
    If Trim(offDays) <> "" Then
        ' Gamit space (" ") imbes na comma (",")
        dayArr = Split(offDays, " ")
        ' Loop backwards to avoid skipping rows after deletion
        For i = ws.Cells(ws.Rows.Count, "E").End(xlUp).Row To 1 Step -1
            For Each d In dayArr
                If Day(ws.Cells(i, "E").Value) = CLng(Trim(d)) Then
                    ws.Rows(i).Delete
                    Exit For
                End If
            Next d
        Next i
    End If

    ' 7. Fill down A and D to match Column E rows
    lastRow = ws.Cells(ws.Rows.Count, "E").End(xlUp).Row
    
    ' Clear old data in A and D
    ws.Range("A:A").ClearContents
    ws.Range("D:D").ClearContents
    
    ' Fill Column A with same value as A1 (stored earlier)
    ws.Range("A1").Value = valA
    ws.Range("A1:A" & lastRow).Value = valA
    
    ' Fill Column D with same value as D1 (stored earlier)
    ws.Range("D1").Value = valD
    ws.Range("D1:D" & lastRow).Value = valD


    
    MsgBox "Cleaning complete. Dates added in Column E, F and G set to General, absent days removed, and A/D filled down."
End Sub

