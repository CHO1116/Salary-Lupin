Attribute VB_Name = "Module2"
Option Explicit
Private sessionKey As String, pos As Long
Public Sub BeginEntry()
 sessionKey = "S" & Format$(Now, "yyyymmddhhnnss") & "-" & Hex$(CLng(Rnd * 1000000000))
 pos = 0
 LogEntry CDbl(Date), 0, 0
End Sub
Public Sub LogEntry(ByVal d As Double, ByVal dt As Double, ByVal cost As Double)
 With Sheet1
  If pos > 0 Then
   If .Cells(pos, 24).Value2 <> d Then pos = 0
  End If
  If pos = 0 Then
   pos = .Cells(.Rows.Count, 23).End(xlUp).Row + 1
   .Cells(pos, 23).Value2 = sessionKey & "-" & CLng(d)
   .Cells(pos, 24).Value2 = d
  End If
  .Cells(pos, 25).Value2 = .Cells(pos, 25).Value2 + dt
  .Cells(pos, 26).Value2 = .Cells(pos, 26).Value2 + cost
 End With
End Sub

Public Function ReadLog(s As Worksheet) As Variant
 Dim n&, i&, j&, a, b, tag$
 If s.Range("W1").Value2 = "Ledger8" Then
  n = s.Cells(s.Rows.Count, 23).End(xlUp).Row
  If n < 2 Then Exit Function
  a = s.Range("W2:AE" & n).Value2
 Else
  n = s.Cells(s.Rows.Count, 1).End(xlUp).Row
  If n < 36 Then Exit Function
  If n > 20000 Then Err.Raise 5
  tag = "L5-"
  If s.Parent.Worksheets.Count > 1 Then tag = "L6-"
  If Not IsEmpty(s.Range("U1").Value2) Then tag = "L7-"
  b = s.Range("A36:D" & n).Value2
  ReDim a(1 To n - 35, 1 To 9)
  For i = 1 To n - 35
   a(i, 1) = tag & CLng(b(i, 1))
   a(i, 2) = b(i, 1)
   a(i, 3) = b(i, 2)
   a(i, 4) = b(i, 4)
   If IsEmpty(a(i, 4)) Then a(i, 4) = b(i, 3)
  Next
 End If
 For i = 1 To UBound(a)
  If Not (a(i, 1) Like "S#*-[0-9A-F]*-#*" Or a(i, 1) Like "L[567]-#*") Then Err.Raise 5
  If a(i, 1) Like "*[!SL0-9A-F-]*" Then Err.Raise 5
  For j = 2 To 9
   If j > 4 And IsEmpty(a(i, j)) Then a(i, j) = 0#
   If VarType(a(i, j)) <> vbDouble Or a(i, j) < 0 Then Err.Raise 5
  Next
  If a(i, 2) < 1 Or a(i, 2) <> Int(a(i, 2)) Or a(i, 2) > CDbl(Date) Then Err.Raise 5
  If a(i, 5) > a(i, 3) Or a(i, 6) > a(i, 4) Then Err.Raise 5
 Next
 ReadLog = a
End Function

' Each session ends at most once via Q. Store flags by session for repeat imports.
Public Sub RecordResult(ByVal lines As Long)
 LogEntry CDbl(Date), 0, 0
 With Sheet1
  If lines = 0 Then
   .Cells(pos, 29).Value2 = 1
  Else
   .Cells(pos, 31).Value2 = .Cells(pos, 31).Value2 + lines
   If lines > .Cells(pos, 30).Value2 Then .Cells(pos, 30).Value2 = lines
  End If
 End With
End Sub
