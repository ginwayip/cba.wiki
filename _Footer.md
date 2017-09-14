Function ran(r As Integer)
   ran = Int((r * Rnd) + 1)
End Function

Function ran24()
   ran24 = Int((2 * Rnd) + 1) * 2
End Function

Function checkgame(n As Integer)
    If n = 0 Then
        go = 0
        For ro = 1 To 3
            For cl = 1 To 3
                o = ro - 1
                p = ro + 1
                q = cl - 1
                r = cl + 1
                If o < 1 Then ' don't beyond the game area
                    o = p
                End If
                If q < 1 Then
                    q = r
                End If
                If p > 3 Then
                    p = o
                End If
                If r > 3 Then
                    r = q
                End If
                If Cells(ro, cl).Value <> Cells(o, cl).Value And Cells(ro, cl).Value <> Cells(p, cl).Value And Cells(ro, cl).Value <> Cells(ro, q).Value And Cells(ro, cl).Value <> Cells(ro, r).Value Then
                    go = go
                Else: go = go + 1
                End If
            Next cl
        Next ro
        If go = 0 Then 'all besides different
            checkgame = MsgBox("Game Over, final score is " & Cells(4, 2).Value)
            Sheet1.CommandButton1.Enabled = False
            Sheet1.CommandButton2.Enabled = False
            Sheet1.CommandButton3.Enabled = False
            Sheet1.CommandButton4.Enabled = False
        End If
    End If
End Function

Function score()
score = WorksheetFunction.Sum(Sheet1.Range("a1:c3"))
Cells(4, 2).Value = score
End Function