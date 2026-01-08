Attribute VB_Name = "Module2"
Sub toTime_24HrFix()
Attribute toTime_24HrFix.VB_ProcData.VB_Invoke_Func = "T\n14"
    Dim ws As Worksheet
    Dim lastRowF As Long, lastRowG As Long, lastRow As Long
    Dim r As Long, v As Variant, s As String, t As Date

    Set ws = ActiveSheet

    lastRowF = ws.Cells(ws.Rows.Count, "F").End(xlUp).Row
    lastRowG = ws.Cells(ws.Rows.Count, "G").End(xlUp).Row
    lastRow = Application.WorksheetFunction.Max(1, lastRowF, lastRowG)

    ' ---- F column ----
    For r = 1 To lastRow
        v = Trim(ws.Cells(r, "F").Value)
        If Len(v) > 0 Then
            s = CStr(v)

            ' If numeric (e.g. 930 or 1330)
            If IsNumeric(s) And (Len(s) = 3 Or Len(s) = 4) Then
                If Len(s) = 3 Then s = "0" & s
                s = Left(s, 2) & ":" & Right(s, 2)
            End If

            ' Try to interpret as time
            On Error Resume Next
            t = CDate(s)
            On Error GoTo 0

            ' If time successfully parsed
            If t <> 0 Then
                ' If hour < 12 and no AM/PM specified, assume AM
                ' Do nothing for AM (since it’s correct)
                ws.Cells(r, "F").Value = t
                ws.Cells(r, "F").NumberFormat = "HH:MM"
            End If
        End If
    Next r

    ' ---- G column ----
    For r = 1 To lastRow
        v = Trim(ws.Cells(r, "G").Value)
        If Len(v) > 0 Then
            s = CStr(v)

            If IsNumeric(s) And (Len(s) = 3 Or Len(s) = 4) Then
                If Len(s) = 3 Then s = "0" & s
                s = Left(s, 2) & ":" & Right(s, 2)
            End If

            On Error Resume Next
            t = CDate(s)
            On Error GoTo 0

            ' If valid time
            If t <> 0 Then
                ' Convert to 24-hour only if text was ambiguous (no AM/PM)
                ' If user’s intent is PM (e.g., times that appear too early)
                If Hour(t) < 12 And InStr(1, s, "M", vbTextCompare) = 0 And Hour(t) >= 1 Then
                    t = t + TimeSerial(12, 0, 0)
                End If

                ws.Cells(r, "G").Value = t
                ws.Cells(r, "G").NumberFormat = "HH:MM"
            End If
        End If
    Next r

    MsgBox "? Done: Added colons and converted to proper 24-hour times."
End Sub

