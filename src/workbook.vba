Option Explicit
Private upcoming As Long, stored As Long, currentId As Long
Private swapped As Boolean, stamp As Double

Private Sub Workbook_Deactivate()
 Sheet1.PauseGame
End Sub
Private Sub Workbook_BeforeClose(Cancel As Boolean)
 Sheet1.PauseGame
End Sub
Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
 Sheet1.PauseGame
End Sub

Public Sub ResetQueue()
 upcoming = 1 + Int(27 * Rnd)
 stored = 0
End Sub

Public Function Pick(ByVal exchange As Boolean) As Long
 Dim tmp As Long
 If exchange Then
  If swapped Then Exit Function
  tmp = stored
  stored = currentId
 End If
 swapped = exchange
 If tmp = 0 Then
  tmp = upcoming
  upcoming = 1 + Int(27 * Rnd)
 End If
 currentId = tmp
 Pick = tmp
 Previews
End Function

Public Function LayoutOf(ByVal piece As Long) As String
 Dim forms
 forms = Array("56","526","546","5236","52468","51236","52348","54169","54679")
 LayoutOf = forms((piece - 1) \ 3)
End Function

Private Sub Preview(ByVal box As Range, ByVal piece As Long)
 Dim a(1 To 3, 1 To 3) As Variant, i As Long, k As Long, pattern As String
 If piece > 0 Then
  pattern = LayoutOf(piece)
  For i = 1 To Len(pattern)
   k = Val(Mid$(pattern, i, 1)) - 1
   a(1 + k \ 3, 1 + k Mod 3) = 1 + ((piece - 1) Mod 3)
  Next
 End If
 box.Value2 = a
End Sub

Public Sub Previews()
 Preview Sheet1.Range("E26:G28"), upcoming
 Preview Sheet1.Range("M26:O28"), stored
End Sub

Public Sub StartClock()
 Module2.BeginEntry
 stamp = CDbl(Now)
 Previews
End Sub

Public Sub Account()
 Dim t As Double, d As Double, dt As Double, rate As Double
 Dim r As Long, hit As Variant
 t = CDbl(Now)
 With Sheet1
  If  .Range("C31").Value2 > 0 Then rate = .Range("C30").Value2 * 24 / .Range("C31").Value2
  Do While stamp > 0 And stamp < t
   d = Int(stamp)
   dt = Application.Min(t, d + 1) - stamp
   hit = Application.Match(d, .Range("A36:A20000"), 0)
   If IsError(hit) Then
    r = .Cells(.Rows.Count, 1).End(xlUp).Row + 1
    .Cells(r, 1).NumberFormat = "yyyy-mm-dd"
    .Cells(r, 2).NumberFormat = "[h]:mm:ss"
    .Cells(r, 3).NumberFormat = .Range("Q27").NumberFormat
    .Cells(r, 1).Value2 = d
   Else
    r = 35 + hit
   End If
   .Cells(r, 2).Value2 = .Cells(r, 2).Value2 + dt
   .Cells(r, 4).Value2 = .Cells(r, 4).Value2 + dt * rate
   .Cells(r, 3).Value2 = Application.Round(.Cells(r, 4).Value2, 0)
   Module2.LogEntry d, dt, dt * rate
   stamp = stamp + dt
  Loop
 End With
 stamp = t
End Sub

Public Sub FinishClock()
 Account
 stamp = 0
 Sheet1.Range("E26:G28,M26:O28").ClearContents
End Sub

Public Function LegacyData(s As Worksheet, ByRef cfg, ByRef best, ByRef x, ByRef y) As Boolean
 If s.Range("M2").Value2 <> Sheet1.Range("P2").Value2 Then Exit Function
 If s.Range("M3").Value2 <> Sheet1.Range("P3").Value2 Then Exit Function
 cfg = s.Range("C27:C29").Value2
 best = s.Range("N3").Value2
 x = s.Range("N22").Value2
 y = s.Range("N23").Value2
 LegacyData = True
End Function
