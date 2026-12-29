Attribute VB_Name = "Module4"
Option Explicit
Private streak As Long, total As Double, halfStep As Boolean

Public Sub ResetRound()
 streak = 0
 total = 0
 halfStep = False
 ShowScore
End Sub

Private Sub ShowScore()
 With Sheet1
  .Range("B3").Value2 = streak
  .Range("C3").Value2 = total
  If total > .Range("Q28").Value2 Then .Range("Q28").Value2 = total
 End With
End Sub

Public Sub Tally(ByVal cleared As Long)
 If cleared = 0 Then
  streak = 0
 Else
  streak = streak + 1
  total = total + 100# * cleared * cleared + 50# * (streak - 1)
 End If
 ShowScore
End Sub

Private Function LevelIndex() As Long
 Dim choice
 choice = Application.Match(Sheet1.Range("D3").Value2, Sheet1.Range("AF1:AF3"), 0)
 LevelIndex = 2
 If Not IsError(choice) Then LevelIndex = choice
End Function

Public Function NextId() As Long
 Select Case LevelIndex()
  Case 1
   NextId = 1 + Int(12 * Rnd)
  Case 3
   NextId = 13 + Int(15 * Rnd)
  Case Else
   NextId = 1 + Int(27 * Rnd)
 End Select
End Function

Public Sub Advance()
 Dim level As Long, twice As Boolean
 level = LevelIndex()
 If level = 1 Then
  halfStep = Not halfStep
  If halfStep Then Exit Sub
 Else
  halfStep = False
 End If
 ' Never advance the next piece if this tick locks the current one.
 If level = 3 Then twice = Sheet1.Fits(0, 1) And Sheet1.Fits(0, 2)
 Sheet1.Fall
 If twice Then Sheet1.Fall
End Sub

Public Function Distance() As Long
 Dim n As Long
 Do While Sheet1.Fits(0, n + 1)
  n = n + 1
 Loop
 Distance = n
End Function
