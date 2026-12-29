Option Explicit
Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
 If Target.Address <> "$B$28" Then Exit Sub
 Cancel = True
 Dim highScore As Double, timesIn
 Dim f, b As Workbook, w As Workbook, s As Worksheet, a, cfg, best, n&, i&, j&, k&, t&, old&, ev As Boolean, msg&, v, x, y
 On Error GoTo fail
 f = Application.GetOpenFilename("Excel (*.xlsm),*.xlsm")
 If VarType(f) = vbBoolean Then Exit Sub
 msg = 2
 For Each b In Application.Workbooks
  If StrComp(b.Name, Dir(f), 1) = 0 Then GoTo done
 Next
 old = Application.AutomationSecurity
 ev = Application.EnableEvents
 Application.EnableEvents = False
 Application.AutomationSecurity = 3
 Set w = Workbooks.Open(f, 0, True, IgnoreReadOnlyRecommended:=True, AddToMru:=False)
 Application.AutomationSecurity = old
 Set s = w.Worksheets(Sheet1.Name)
 msg = 3
 If w.Date1904 Then GoTo done
 If s.Range("A35").Value2 <> Sheet1.Range("A35").Value2 Then
  If Not Module5.LegacyData(s, cfg, best, x, y) Then GoTo done
  n = 35
 Else
 If s.Range("P3").Value2 <> Sheet1.Range("P3").Value2 Then GoTo done
 cfg = s.Range("C30:C32").Value2
 best = s.Range("Q3").Value2
 If ValidNum(s.Range("Q28").Value2) Then highScore = s.Range("Q28").Value2
 n = s.Cells(s.Rows.Count, 1).End(xlUp).Row
 x = s.Range("U1").Value2
 y = s.Range("U2").Value2
 If IsEmpty(x) Then x = 0#
 If IsEmpty(y) Then y = 0#
 End If
 If Not ValidNum(x) Or Not ValidNum(y) Then GoTo done
 If Not ValidNum(best) Then GoTo done
 For i = 1 To 3
  If Not ValidNum(cfg(i, 1)) Or cfg(i, 1) <= 0 Then GoTo done
 Next
 If n > 35 Or s.Range("W1").Value2 = "Ledger8" Then a = Module2.ReadLog(s)
 timesIn = Module5.ShiftTimes(s)
 w.Close False
 Set w = Nothing
 k = Module3.MergeLog(a)
 If k < 0 Then
  msg = 6
  GoTo done
 End If
 With Sheet1
  .Range("U1") = Application.Max(x, .Range("U1"))
  .Range("U2") = Application.Max(y, .Range("U2"))
  If IsArray(timesIn) Then .Range("B1:C1").Value2 = timesIn
  .Range("C30:C32").Value2 = cfg
  .Range("Q28").Value2 = Application.Max(highScore, .Range("Q28").Value2)
  .Range("Q3").Value2 = Application.Max(best, .Range("Q3").Value2)
 End With
 msg = 1
 GoTo done
fail:
 msg = 3
done:
 On Error Resume Next
 If Not w Is Nothing Then w.Close False
 If old Then
  Application.AutomationSecurity = old
  Application.EnableEvents = ev
 End If
 Me.Activate
 ThisWorkbook.Worksheets(1).Calculate
 Me.Calculate
 Sheet3.RefreshReview
 MsgBox Me.Cells(msg, 11).Value & IIf(msg = 1, " " & k, ""), vbInformation
End Sub
Private Function ValidNum(ByVal v) As Boolean
 If VarType(v) = vbDouble Then ValidNum = v >= 0
End Function
