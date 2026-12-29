Attribute VB_Name = "Module5"
Option Explicit
Private due As Date, task As String, pending As Boolean

' Recalculate formulas only. This callback never changes the game or the ledger.
Public Sub RefreshShift()
 On Error GoTo stopped
 If pending Then Exit Sub
 If Not (ActiveWorkbook Is ThisWorkbook) Then Exit Sub
 If Not (ActiveSheet Is Sheet1) Then Exit Sub
 Sheet1.Range("AG1:AG9").Calculate
 Sheet1.Range("E2:O3").Calculate
 Sheet1.Range("A1:R1").Calculate
 task = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!Module5.ShiftTick"
 due = Now + TimeSerial(0, 0, 1)
 Application.OnTime due, task
 pending = True
 Exit Sub
stopped:
 pending = False
End Sub

Public Sub ShiftTick()
 pending = False
 RefreshShift
End Sub

Public Sub StopShift()
 On Error Resume Next
 If pending Then Application.OnTime due, task, , False
 pending = False
End Sub

Public Function ShiftTimes(s As Worksheet) As Variant
 Dim vals, i As Long
 If s.Range("AG10").Value2 <> "Shift1" Then Exit Function
 vals = s.Range("B1:C1").Value2
 For i = 1 To 2
  If VarType(vals(1, i)) <> vbDouble Then Exit Function
  If vals(1, i) < 0 Or vals(1, i) >= 1 Then Exit Function
 Next
 If vals(1, 1) <> vals(1, 2) Then ShiftTimes = vals
End Function

Public Function LegacyData(s As Worksheet, ByRef cfg, ByRef best, ByRef x, ByRef y) As Boolean
 If s.Range("M2").Value2 <> Sheet1.Range("P2").Value2 Then Exit Function
 If s.Range("M3").Value2 <> Sheet1.Range("P3").Value2 Then Exit Function
 cfg = s.Range("C27:C29").Value2
 best = s.Range("N3").Value2
 x = s.Range("N22").Value2
 y = s.Range("N23").Value2
 LegacyData = True
End Function
