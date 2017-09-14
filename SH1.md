Sub up()
Dim i As Integer
Dim n As Integer
Dim r As Integer
Dim c As Integer
Dim rd As Integer
Dim rdce As Integer
For i = 1 To 3

 'row1 = ""
    If Cells(1, i).Value = "" Then
        'all blank
        If Cells(3, i).Value = "" And Cells(2, i).Value = Cells(3, i).Value Then
            Cells(1, i).Value = ""
        'all number up to top
        ElseIf Cells(2, i).Value = Cells(3, i).Value Or Cells(2, i).Value = "" Or Cells(3, i).Value = "" Then
                Cells(1, i).Value = Cells(2, i).Value + Cells(3, i).Value
                Cells(3, i).Value = ""
                Cells(2, i).Value = ""
            Else: Cells(1, i).Value = Cells(2, i).Value
                  Cells(2, i).Value = Cells(3, i).Value
                  Cells(3, i).Value = ""
        End If
    End If

'row1 <> blank
    If Cells(1, i).Value <> "" Then
        If (Cells(1, i).Value = Cells(2, i).Value) Then
            Cells(1, i).Value = Cells(1, i).Value + Cells(2, i).Value
            If Cells(3, i).Value = "" Then
                Cells(2, i).Value = ""
            Else: Cells(2, i).Value = Cells(3, i).Value
                Cells(3, i).Value = ""
            End If
        ElseIf Cells(2, i).Value <> 0 Then
                If Cells(2, i).Value = Cells(3, i).Value Then
                    Cells(2, i).Value = Cells(2, i).Value + Cells(3, i).Value
                    Cells(3, i).Value = ""
                End If
        ElseIf Cells(1, i).Value = Cells(3, i).Value Then
                Cells(1, i).Value = Cells(1, i).Value + Cells(3, i).Value
                Cells(3, i).Value = ""
        End If
        If Cells(2, i).Value = "" And Cells(3, i).Value <> "" Then
            Cells(2, i).Value = Cells(3, i).Value
            Cells(3, i).Value = ""
        End If
    End If
Next i
'n = blank number
n = 9 - Application.WorksheetFunction.Count(Sheet1.Range("A1:c3"))
checkgame (n)
'rd = random 2, 4
rd = Int((2 * Rnd) + 1) * 2
'rdce = random 1 to n
rdce = Int((n * Rnd) + 1)
' j = clock
j = 0
For r = 1 To 3
    For c = 1 To 3
        If Cells(r, c).Value = "" Then
            j = j + 1
            If j = rdce Then
                Cells(r, c).Value = rd
            End If
        End If
    Next c
Next r
score
End Sub

Sub down()
Dim i As Integer
Dim n As Integer
Dim r As Integer
Dim c As Integer
Dim rd As Integer
Dim rdce As Integer
For i = 1 To 3

 'row3 = ""
    If Cells(3, i).Value = "" Then
        'all blank
        If Cells(1, i).Value = "" And Cells(2, i).Value = Cells(1, i).Value Then
            Cells(3, i).Value = ""
        'all number down to bottom
        ElseIf Cells(2, i).Value = Cells(1, i).Value Or Cells(2, i).Value = "" Or Cells(1, i).Value = "" Then
                Cells(3, i).Value = Cells(2, i).Value + Cells(1, i).Value
                Cells(1, i).Value = ""
                Cells(2, i).Value = ""
            Else: Cells(3, i).Value = Cells(2, i).Value
                  Cells(2, i).Value = Cells(1, i).Value
                  Cells(1, i).Value = ""
        End If
    End If

'row3 <> blank
    If Cells(3, i).Value <> "" Then
        If (Cells(3, i).Value = Cells(2, i).Value) Then
            Cells(3, i).Value = Cells(3, i).Value + Cells(2, i).Value
            If Cells(1, i).Value = "" Then
                Cells(2, i).Value = ""
            Else: Cells(2, i).Value = Cells(1, i).Value
                Cells(1, i).Value = ""
            End If
        ElseIf Cells(2, i).Value <> 0 Then
                If Cells(2, i).Value = Cells(1, i).Value Then
                    Cells(2, i).Value = Cells(2, i).Value + Cells(1, i).Value
                    Cells(1, i).Value = ""
                End If
        ElseIf Cells(3, i).Value = Cells(1, i).Value Then
                Cells(3, i).Value = Cells(3, i).Value + Cells(1, i).Value
                Cells(1, i).Value = ""
        End If
        If Cells(2, i).Value = "" And Cells(1, i).Value <> "" Then
            Cells(2, i).Value = Cells(1, i).Value
            Cells(1, i).Value = ""
        End If
    End If
Next i
'n = blank number
n = 9 - Application.WorksheetFunction.Count(Sheet1.Range("A1:c3"))
checkgame (n)
'rd = random 2, 4
rd = Int((2 * Rnd) + 1) * 2
'rdce = random 1 to n
rdce = Int((n * Rnd) + 1)
' j = clock
j = 0
For r = 1 To 3
    For c = 1 To 3
        If Cells(r, c).Value = "" Then
            j = j + 1
            If j = rdce Then
                Cells(r, c).Value = rd
            End If
        End If
    Next c
Next r
score
End Sub

Sub left()
Dim i As Integer
Dim n As Integer
Dim r As Integer
Dim c As Integer
Dim rd As Integer
Dim rdce As Integer
For i = 1 To 3

 'col1 = ""
    If Cells(i, 1).Value = "" Then
        'all blank
        If Cells(i, 3).Value = "" And Cells(i, 2).Value = Cells(i, 3).Value Then
            Cells(i, 1).Value = ""
        'all number left to left
        ElseIf Cells(i, 2).Value = Cells(i, 3).Value Or Cells(i, 2).Value = "" Or Cells(i, 3).Value = "" Then
                Cells(i, 1).Value = Cells(i, 2).Value + Cells(i, 3).Value
                Cells(i, 3).Value = ""
                Cells(i, 2).Value = ""
            Else: Cells(i, 1).Value = Cells(i, 2).Value
                  Cells(i, 2).Value = Cells(i, 3).Value
                  Cells(i, 3).Value = ""
        End If
    End If

'col1 <> blank
    If Cells(i, 1).Value <> "" Then
        If (Cells(i, 1).Value = Cells(i, 2).Value) Then
            Cells(i, 1).Value = Cells(i, 1).Value + Cells(i, 2).Value
            If Cells(i, 3).Value = "" Then
                Cells(i, 2).Value = ""
            Else: Cells(i, 2).Value = Cells(i, 3).Value
                Cells(i, 3).Value = ""
            End If
        ElseIf Cells(i, 2).Value <> 0 Then
                If Cells(i, 2).Value = Cells(i, 3).Value Then
                    Cells(i, 2).Value = Cells(i, 2).Value + Cells(i, 3).Value
                    Cells(i, 3).Value = ""
                End If
        ElseIf Cells(i, 1).Value = Cells(i, 3).Value Then
                Cells(i, 1).Value = Cells(i, 1).Value + Cells(i, 3).Value
                Cells(i, 3).Value = ""
        End If
        If Cells(i, 2).Value = "" And Cells(i, 3).Value <> "" Then
            Cells(i, 2).Value = Cells(i, 3).Value
            Cells(i, 3).Value = ""
        End If
    End If
Next i
'n = blank number
n = 9 - Application.WorksheetFunction.Count(Sheet1.Range("A1:c3"))
checkgame (n)
'rd = random 2, 4
rd = Int((2 * Rnd) + 1) * 2
'rdce = random 1 to n
rdce = Int((n * Rnd) + 1)
' j = clock
j = 0
For r = 1 To 3
    For c = 1 To 3
        If Cells(r, c).Value = "" Then
            j = j + 1
            If j = rdce Then
                Cells(r, c).Value = rd
            End If
        End If
    Next c
Next r
score
End Sub

Sub right()
Dim i As Integer
Dim n As Integer
Dim r As Integer
Dim c As Integer
Dim rd As Integer
Dim rdce As Integer
For i = 1 To 3

 'col3 = ""
    If Cells(i, 3).Value = "" Then
        'all blank
        If Cells(i, 1).Value = "" And Cells(i, 2).Value = Cells(i, 1).Value Then
            Cells(i, 3).Value = ""
        'all number right to right
        ElseIf Cells(i, 2).Value = Cells(i, 1).Value Or Cells(i, 2).Value = "" Or Cells(i, 1).Value = "" Then
                Cells(i, 3).Value = Cells(i, 2).Value + Cells(i, 1).Value
                Cells(i, 1).Value = ""
                Cells(i, 2).Value = ""
            Else: Cells(i, 3).Value = Cells(i, 2).Value
                  Cells(i, 2).Value = Cells(i, 1).Value
                  Cells(i, 1).Value = ""
        End If
    End If

'col3 <> blank
    If Cells(i, 3).Value <> "" Then
        If (Cells(i, 3).Value = Cells(i, 2).Value) Then
            Cells(i, 3).Value = Cells(i, 3).Value + Cells(i, 2).Value
            If Cells(i, 1).Value = "" Then
                Cells(i, 2).Value = ""
            Else: Cells(i, 2).Value = Cells(i, 1).Value
                Cells(i, 1).Value = ""
            End If
        ElseIf Cells(i, 2).Value <> 0 Then
                If Cells(i, 2).Value = Cells(i, 1).Value Then
                    Cells(i, 2).Value = Cells(i, 2).Value + Cells(i, 1).Value
                    Cells(i, 1).Value = ""
                End If
        ElseIf Cells(i, 3).Value = Cells(i, 1).Value Then
                Cells(i, 3).Value = Cells(i, 3).Value + Cells(i, 1).Value
                Cells(i, 1).Value = ""
        End If
        If Cells(i, 2).Value = "" And Cells(i, 1).Value <> "" Then
            Cells(i, 2).Value = Cells(i, 1).Value
            Cells(i, 1).Value = ""
        End If
    End If
Next i
'n = blank number
n = 9 - Application.WorksheetFunction.Count(Sheet1.Range("A1:c3"))
checkgame (n)
'If n = 0 Then
'    MsgBox ("Game Over")
'End If
'rd = random 2, 4
rd = Int((2 * Rnd) + 1) * 2
'rdce = random 1 to n
rdce = Int((n * Rnd) + 1)
' j = clock
j = 0
For r = 1 To 3
    For c = 1 To 3
        If Cells(r, c).Value = "" Then
            j = j + 1
            If j = rdce Then
                Cells(r, c).Value = rd
            End If
        End If
    Next c
Next r
score
End Sub

Sub start()
Sheet1.Range("A1:c3").ClearContents
rd = Int((2 * Rnd) + 1) * 2
rd1 = Int((9 * Rnd) + 1)
rd2 = Int(((18 * Rnd) + 2) / 2)
j = 0
k = 0
For r = 1 To 3
    For c = 1 To 3
        If Cells(r, c).Value = "" Then
            j = j + 1
            If j = rd1 Then
                Cells(r, c).Value = ran24
            End If
        End If
    Next c
Next r
For r = 1 To 3
    For c = 1 To 3
        If Cells(r, c).Value = "" Then
            k = k + 1
            If k = rd2 Then
                Cells(r, c).Value = ran24
            End If
        End If
    Next c
Next r
score
End Sub


Private Sub CommandButton1_Click()
Sheet1.Unprotect
up
Sheet1.Protect
End Sub

Private Sub CommandButton2_Click()
Sheet1.Unprotect
down
Sheet1.Protect
End Sub

Private Sub CommandButton3_Click()
Sheet1.Unprotect
left
Sheet1.Protect
End Sub

Private Sub CommandButton4_Click()
Sheet1.Unprotect
right
Sheet1.Protect
End Sub

Private Sub CommandButton5_Click()
Sheet1.Unprotect
start
Sheet1.CommandButton1.Enabled = True
Sheet1.CommandButton2.Enabled = True
Sheet1.CommandButton3.Enabled = True
Sheet1.CommandButton4.Enabled = True
Sheet1.Protect
End Sub