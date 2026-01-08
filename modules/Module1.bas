Attribute VB_Name = "Module1"
Sub zFormat()
Attribute zFormat.VB_ProcData.VB_Invoke_Func = "F\n14"
    Dim ws As Worksheet
    Set ws = ActiveSheet
    
    ' Format Column E as mm/dd/yy
    ws.Columns("E").NumberFormat = "mm/dd/yyyy"
    
    ' Format Columns F and G as hh:mm
    ws.Columns("B").NumberFormat = "hh:mm"
    ws.Columns("C").NumberFormat = "hh:mm"
    ws.Columns("F").NumberFormat = "hh:mm"
    ws.Columns("G").NumberFormat = "hh:mm"
    
      
    ' Duplicate the first row
    ws.Rows(1).Copy
    ws.Rows(2).Insert Shift:=xlDown
    
    MsgBox "Formatting complete: E as mm/dd/yyyy, B,C,F,G as hh:mm"
End Sub
