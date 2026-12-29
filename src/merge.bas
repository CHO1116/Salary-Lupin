Attribute VB_Name = "Module3"
Option Explicit
Private Function LookupRow(idx As Collection, ByVal key As String) As Long
 On Error Resume Next
 LookupRow = idx(key)
End Function
Public Function MergeLog(a) As Long
 Dim idx As New Collection, days As New Collection, prior As New Collection
 Dim m&, n&, i&, j&, r&, h&, d&, key$, dt#, amt#, choice&, changed&, data, daily, orig, oldDays
 If IsEmpty(a) Then Exit Function
 With Sheet1
  n = .Cells(.Rows.Count, 23).End(xlUp).Row - 1
  m = .Cells(.Rows.Count, 1).End(xlUp).Row - 35
  data = .Range("W2").Resize(n + UBound(a), 9).Value2
  daily = .Range("A36").Resize(m + UBound(a), 4).Value2
  For i = 1 To n
   idx.Add i, data(i, 1)
   If Left$(data(i, 1), 1) = "L" Then
    key = "D" & data(i, 2)
    If LookupRow(prior, key) = 0 Then prior.Add i, key
   End If
  Next
  For i = 1 To m
   days.Add i, "D" & daily(i, 1)
  Next
  For i = 1 To UBound(a)
   key = a(i, 1)
   d = a(i, 2)
   r = LookupRow(idx, key)
   h = LookupRow(days, "D" & d)
   If r = 0 Then
    n = n + 1
    r = n
    idx.Add r, key
    data(r, 1) = key
    data(r, 2) = d
    data(r, 5) = a(i, 5)
    data(r, 6) = a(i, 6)
    If Left$(key, 1) = "L" And LookupRow(prior, "D" & d) > 0 And a(i, 5) = 0 Then
     choice = MsgBox(Format$(d, "yyyy-mm-dd") & vbCrLf & Sheet2.Range("K4").Value & Format$(a(i, 4), "#,##0") & vbCrLf & Sheet2.Range("K5").Value, vbYesNoCancel + vbDefaultButton2)
     If choice = vbCancel Then MergeLog = -1: Exit Function
     If choice = vbNo Then
      data(r, 5) = a(i, 3)
      data(r, 6) = a(i, 4)
     End If
    End If
    data(r, 3) = data(r, 5)
    data(r, 4) = data(r, 6)
   End If
   If data(r, 2) <> d Then Err.Raise 5
   For j = 7 To 9
    If a(i, j) > data(r, j) Then data(r, j) = a(i, j)
   Next
   dt = a(i, 3) - data(r, 3)
   amt = a(i, 4) - data(r, 4)
   If dt > 0 And amt >= 0 Then
    If h = 0 Then
     m = m + 1
     If m > 19965 Then Err.Raise 5
     h = m
     days.Add h, "D" & d
     daily(h, 1) = d
    End If
    data(r, 3) = a(i, 3)
    data(r, 4) = a(i, 4)
    daily(h, 2) = daily(h, 2) + dt
    daily(h, 4) = daily(h, 4) + amt
    daily(h, 3) = Application.Round(daily(h, 4), 0)
    changed = changed + 1
   End If
  Next
  .Range("W2").Resize(n, 9).Value2 = data
  If m Then .Range("A36").Resize(m, 4).Value2 = daily
 End With
 MergeLog = changed
End Function
