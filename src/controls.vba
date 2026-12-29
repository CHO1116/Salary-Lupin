Option Explicit
Private grid(1 To 19, 1 To 11) As Integer
Private dx(0 To 4) As Long, dy(0 To 4) As Long, ink(0 To 4) As Integer
Private px As Long, py As Long, last As Long, points As Long
Private running As Boolean

Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
 If Target.Address <> "$D$2" Then Exit Sub
 Cancel = True
 If running Then
  PauseGame
 ElseIf py = 0 Then
  NewGame
 Else
  ResumeGame
 End If
End Sub

Private Sub Worksheet_Activate()
 Module5.RefreshShift
End Sub
Private Sub Worksheet_Deactivate()
 Module5.StopShift
 PauseGame
End Sub

Public Sub PauseGame()
 On Error Resume Next
 Module1.StopTimer
 If running Then
  running = False
  Module1.KeysOn False
  ThisWorkbook.FinishClock
  Module1.ShowPlan
  Me.Range("D2").Value = "Hold"
 End If
End Sub

Private Sub NewGame()
 PauseGame
 Randomize
 ThisWorkbook.ResetQueue
 Erase grid
 points = 0
 Module4.ResetRound
 Spawn
 ResumeGame
End Sub

Private Sub ResumeGame()
 If running Or py = 0 Then Exit Sub
 On Error GoTo failed
 running = True
 ThisWorkbook.StartClock
 Module1.KeysOn True
 Me.Range("D2").Value = "Live"
 Render
 Module1.ScheduleTick
 Exit Sub
failed:
 PauseGame
End Sub

Public Sub Reserve()
 If Not running Then Exit Sub
 Spawn True
 If running Then Render
End Sub
Private Sub Spawn(Optional ByVal swapIn As Boolean = False)
 Dim i As Long, id As Long
 id = ThisWorkbook.Pick(swapIn)
 If id = 0 Then Exit Sub
 px = 6
 Dim pattern As String, k As Long
 pattern = ThisWorkbook.LayoutOf(id)
 last = Len(pattern) - 1
 py = 1
 For i = 0 To last
  k = Val(Mid$(pattern, i + 1, 1)) - 1
  dx(i) = k Mod 3 - 1
  dy(i) = k \ 3 - 1
  If dy(i) < 0 Then py = 2
  ink(i) = 1 + ((id - 1) Mod 3)
 Next
 If Not Fits(0, 0) Then
  PauseGame
  py = 0
  Me.Range("D2").Value = "Closed"
 End If
End Sub

Public Function Fits(ByVal ax As Long, ByVal ay As Long) As Boolean
 Dim i As Long, x As Long, y As Long
 For i = 0 To last
  x = px + ax + dx(i)
  y = py + ay + dy(i)
  If x < 1 Or x > 11 Or y < 1 Or y > 19 Then Exit Function
  If grid(y, x) <> 0 Then Exit Function
 Next
 Fits = True
End Function

Public Sub Slide(ByVal direction As Long)
 If Not running Then Exit Sub
 If Fits(direction, 0) Then px = px + direction
 Render
End Sub
Private Sub TurnPiece(ByVal sign As Long)
 Dim i As Long, tmp As Long
 For i = 1 To last
  tmp = dx(i)
  dx(i) = -sign * dy(i)
  dy(i) = sign * tmp
 Next
End Sub
Public Sub Spin()
 If Not running Then Exit Sub
 TurnPiece 1
 If Not Fits(0, 0) Then TurnPiece -1
 Render
End Sub
Public Sub DropNow()
 If Not running Then Exit Sub
 py = py + Module4.Distance()
 Fall
End Sub
Public Sub Fall()
 Dim i As Long
 If Not running Then Exit Sub
 If Fits(0, 1) Then
  py = py + 1
 Else
  For i = 0 To last
   grid(py + dy(i), px + dx(i)) = ink(i)
  Next
  Module1.ResolveBoard grid, points
  Spawn
 End If
 If running Then Render
End Sub

Public Function IsPlaying() As Boolean
 IsPlaying = running
End Function

Private Sub Render()
 Module1.DrawCells grid, px, py, dx, dy, ink, last, points
End Sub
