Attribute VB_Name = "Module1"
Option Explicit
Private pending As Boolean, due As Date, callback As String
Public Sub StopTimer()
 If pending Then Application.OnTime due, callback, , False
 pending = False
End Sub
Private Function ProcName(ByVal proc As String) As String
 ProcName = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!Module1." & proc
End Function

Public Sub KeysOn(ByVal enable As Boolean)
 Dim keys, actions, i As Long
 keys = Array("{LEFT}", "{RIGHT}", "{UP}", "{DOWN}", " ", "q", "c")
 actions = Array("GoLeft", "GoRight", "Spin", "Fall", "DropNow", "PauseWithQ", "Reserve")
 For i = 0 To UBound(keys)
  If enable Then
   Application.OnKey CStr(keys(i)), ProcName(CStr(actions(i)))
  Else
   Application.OnKey CStr(keys(i))
  End If
 Next
End Sub

Public Sub ScheduleTick()
 due = Now + TimeSerial(0, 0, 1)
 callback = ProcName("BloomTick")
 Application.OnTime due, callback
 pending = True
End Sub

Public Sub BloomTick()
 On Error GoTo failed
 pending = False
 If Not Sheet1.IsPlaying Then Exit Sub
 If Not (ActiveSheet Is Sheet1) Then GoTo failed
 ThisWorkbook.Account
 Module4.Advance
 If Sheet1.IsPlaying Then ScheduleTick
 Exit Sub
failed:
 Sheet1.PauseGame
End Sub

Public Sub ResolveBoard(ByRef grid() As Integer, ByRef points As Long)
 Dim dest As Long, y As Long, x As Long, full As Boolean
 dest = 19
 For y = 19 To 1 Step -1
  full = True
  For x = 1 To 11
   If grid(y, x) = 0 Then
    full = False
    Exit For
   End If
  Next
  If Not full Then
   For x = 1 To 11
    grid(dest, x) = grid(y, x)
   Next
   dest = dest - 1
  End If
 Next
 If dest > 0 Then Module2.RecordResult dest
 Module4.Tally dest
 points = points + dest
 Sheet1.Range("Q2").Value2 = points
 With Sheet1.Range("Q3")
  If points > .Value2 Then .Value2 = points
 End With
 For y = 1 To dest
  For x = 1 To 11
   grid(y, x) = 0
  Next
 Next
End Sub

Public Sub ShowPlan()
 Dim plan(1 To 19, 1 To 11) As Variant
 Dim y As Long, x As Long
 For y = 1 To 19
  For x = 1 To 11
   If x > ((y - 1) Mod 8) And x <= ((y - 1) Mod 8) + 2 + (y Mod 2) Then
    plan(y, x) = 1 + ((y - 1) Mod 3)
   Else
    plan(y, x) = 0
   End If
  Next
 Next
 Sheet1.Range("E5:O23").Value2 = plan
End Sub

Public Sub DrawCells(ByRef grid() As Integer, ByVal px As Long, ByVal py As Long, ByRef dx() As Long, ByRef dy() As Long, ByRef ink() As Integer, ByVal last As Long, ByVal points As Long)
 Dim frame(1 To 19, 1 To 11) As Variant
 Dim x As Long, y As Long, i As Long
 For y = 1 To 19
  For x = 1 To 11
   frame(y, x) = grid(y, x)
  Next
 Next
 If py > 0 Then
  Dim landing As Long
  landing = py + Module4.Distance()
  For i = 0 To last
   frame(landing + dy(i), px + dx(i)) = 7
  Next
  For i = 0 To last
   frame(py + dy(i), px + dx(i)) = ink(i) + 3
  Next
 End If
 Sheet1.Range("E5:O23").Value2 = frame
 Sheet1.Range("Q2").Value2 = points
End Sub
Public Sub GoLeft()
 Sheet1.Slide -1
End Sub
Public Sub GoRight()
 Sheet1.Slide 1
End Sub
Public Sub Spin()
 Sheet1.Spin
End Sub
Public Sub Fall()
 Sheet1.Fall
End Sub
Public Sub DropNow()
 Sheet1.DropNow
End Sub
Public Sub PauseWithQ()
 If Sheet1.IsPlaying Then Module2.RecordResult 0
 Sheet1.PauseGame
End Sub
Public Sub Reserve()
 Sheet1.Reserve
End Sub
