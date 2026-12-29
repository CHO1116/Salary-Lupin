Option Explicit
Private Sub Worksheet_Activate()
 RefreshReview
End Sub

' Imported days may arrive out of order. Only count each run from its first day.
Public Sub RefreshReview()
 Dim dates As New Collection, values, i As Long, d As Long
 Dim longest As Long, span As Long, item
 With Sheet1
  values = .Range("A36:B" & Application.Max(36, .Cells(.Rows.Count, 1).End(xlUp).Row)).Value2
 End With
 For i = 1 To UBound(values)
  If values(i, 2) > 0 Then
   d = CLng(values(i, 1))
   If Not Recorded(dates, d) Then dates.Add d, "D" & d
  End If
 Next
 For Each item In dates
  d = item
  If Not Recorded(dates, d - 1) Then
   span = 1
   Do While Recorded(dates, d + span)
    span = span + 1
   Loop
   If span > longest Then longest = span
  End If
 Next
 If Me.Range("D13").Value2 <> longest Then Me.Range("D13").Value2 = longest
 Me.Calculate
End Sub

Private Function Recorded(days As Collection, ByVal d As Long) As Boolean
 On Error Resume Next
 Recorded = days("D" & d) = d
End Function
