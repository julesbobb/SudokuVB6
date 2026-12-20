Attribute VB_Name = "modCreateSudoku"
'#############################################################################
'This demo project shows how you can create random Sudoku puzzles on the fly.
'The algorithm is based on a very simple principle :
'   - seek a cell with least candidates
'   - fill the cell with one randomly selected candidate
'   - loop until you have all the 81 symbols filled in
'That's it !
'
'Feel free to use this code as you wish in your projects. I made this public
'because there are apparently not too many Sudoku creation algorithms available
'in the web. There must be other ways to do the same thing, so if you invent
'a smarter one - I would be interested to know about it.
'
'(c)2006 - arto.schroderus@pp.inet.fi
'
'#############################################################################

Public arrSudoku() As Variant 'Array to hold the created Sudoku
Option Explicit
Public Function ListCandidates(ArrayIndex As Integer) As String

Dim i As Integer, j As Integer, k As Integer
Dim RowIndex As Integer, ColumnIndex As Integer
Dim BoxStartIndex, inx As Integer, arrSS() As Boolean

ReDim arrSS(9) 'Boolean array : True=Symbol reserved, False=Possible Candidate
'Convert array index into a table index
RowIndex = Int(ArrayIndex / 9)
ColumnIndex = ArrayIndex - (RowIndex * 9)

For j = 1 To 9 'Loop symbols 1 to 9
    arrSS(j) = False 'default
    'Check Puzzle Row for available candidates
    For i = (RowIndex * 9) To ((RowIndex * 9) + 8)
      If arrSudoku(i) = j Then
        arrSS(j) = True 'Reserved
      End If
    Next
    'Check Puzzle Column for available candidates
    For i = ColumnIndex To (72 + ColumnIndex) Step 9
      If arrSudoku(i) = j Then
        arrSS(j) = True 'Reserved
      End If
    Next
Next

'Check Box (3*3 grid) for available candidates
BoxStartIndex = (Int(ArrayIndex / 27) * 27) + (Int(ColumnIndex / 3) * 3)

For i = 0 To 2 'Row counter
  For j = 0 To 2 'Column counter
     inx = BoxStartIndex + (i * 9) + j
     For k = 1 To 9 'Loop symbols 1 to 9
        If arrSudoku(inx) = k Then
            arrSS(k) = True 'Reserved
        End If
     Next
  Next
Next
    
'Return candidates in a string
For i = 1 To 9
    If arrSS(i) = False Then ListCandidates = ListCandidates & i
Next

End Function

Public Sub CreateSudoku()

Dim i As Integer, j As Integer, LeastInCell As Integer, Least As Integer
Dim CandidateCount As Integer, Candidates As String, Temp As String
Dim SymbolCounter As Integer

Randomize
Do
  ReDim arrSudoku(80) 'Clear the Sudoku Array
  SymbolCounter = 0 'Reset symbol counter
  For j = 1 To 81 'We need all the 81 symbols for a standard 9*9 Sudoku
    Least = 10 'Seed value (higher than nbr of possible candidates, i.e. 9)
    For i = 0 To 80 'Loop Sudoku array to find a cell w/ lowest nbr of candidates
      If arrSudoku(i) = 0 Then 'Empty cell - check the candidates
         Temp = ListCandidates(i) 'Save found candidates in a temp string
         CandidateCount = Len(Temp) 'Check the number of found candidates
         '----------------------------------------------------------------
         'In a case no candidates are found, we have a conflicting
         'situation, i.e. puzzle is not valid - let's skip the loop
         'and try again
         If CandidateCount = 0 Then GoTo OOPS
         '----------------------------------------------------------------
         If CandidateCount < Least Then 'Cell has lower nbr of candidates
             Least = CandidateCount 'Save lowest candidate count
             Candidates = Temp 'Save found Candidates string
             LeastInCell = i 'Save array index
         End If
      End If
    Next 'Sudoku array index
    'Update the Sudoku array
    Select Case Len(Candidates)
        'One candidate found, we have to use that
        Case 1: arrSudoku(LeastInCell) = Candidates
        'Several candidates, let's pick one randomly
        Case Else: arrSudoku(LeastInCell) = Val(Mid(Candidates, Rand(1, Least), 1))
    End Select
  Next
  'Check the number of symbols found so far ...
  For i = 0 To 80
    If arrSudoku(i) > 0 Then SymbolCounter = SymbolCounter + 1
  Next
OOPS:
  'Loop until when we have all the symbols filled in
Loop Until SymbolCounter = 81

'--------------------------------------------------------------------------
'Now we should have a solved Sudoku stored in an array. Replace the following
'code depending on how you will implement your game GUI. In this demo we will
'fill the Sudoku grid (TextBox control array) with symbols on Form1
'For i = 0 To 80
'    Form1.txtSymbol(i) = arrSudoku(i)
'Next
'--------------------------------------------------------------------------

End Sub
Public Function Rand(ByVal Low As Long, ByVal High As Long) As Long

'Returns a random number from a given range (Low, High)
Rand = Int((High - Low + 1) * Rnd) + Low

End Function

'Remove clues only while the puzzle can still be solved by singles.
Public Function CreatePuzzleLocks(ByVal TargetClues As Integer) As Variant()
    Dim board(80) As Integer, bestBoard(80) As Integer
    Dim order(80) As Integer, locks(80) As Variant
    Dim attempt As Integer, i As Integer, j As Integer, temp As Integer
    Dim cell As Integer, value As Integer, clues As Integer, bestClues As Integer
    Dim row As Integer, col As Integer, lockCount As Integer

    If TargetClues < 1 Or TargetClues > 81 Then
        Err.Raise 5, "CreatePuzzleLocks", "The clue count must be between 1 and 81."
    End If

    bestClues = 82
    For attempt = 1 To 3
        For i = 0 To 80
            board(i) = CInt(arrSudoku(i))
            order(i) = i
        Next
        For i = 80 To 1 Step -1
            j = Rand(0, i)
            temp = order(i)
            order(i) = order(j)
            order(j) = temp
        Next
        clues = 81
        For i = 0 To 80
            If clues <= TargetClues Then Exit For
            cell = order(i)
            value = board(cell)
            board(cell) = 0
            If SolvableWithSingles(board) Then
                clues = clues - 1
            Else
                board(cell) = value
            End If
        Next
        If clues < bestClues Then
            bestClues = clues
            For i = 0 To 80
                bestBoard(i) = board(i)
            Next
        End If
        If bestClues = TargetClues Then Exit For
    Next

    'The controls and GameLocks use one-based box order, not row-major order.
    For cell = 0 To 80
        If bestBoard(cell) <> 0 Then
            row = cell \ 9
            col = cell Mod 9
            locks(lockCount) = (row \ 3) * 27 + (col \ 3) * 9 + _
                               (row Mod 3) * 3 + (col Mod 3) + 1
            lockCount = lockCount + 1
        End If
    Next
    CreatePuzzleLocks = locks
End Function

Private Function SolvableWithSingles(puzzle() As Integer) As Boolean
    Dim board(80) As Integer, candidates(80) As String
    Dim i As Integer, unit As Integer, position As Integer, cell As Integer
    Dim digit As Integer, found As Integer, foundCell As Integer
    Dim emptyCount As Integer, placed As Boolean

    For i = 0 To 80
        board(i) = puzzle(i)
    Next

    Do
        emptyCount = 0
        placed = False
        For i = 0 To 80
            If board(i) = 0 Then
                emptyCount = emptyCount + 1
                candidates(i) = PuzzleCandidates(board, i)
                If Len(candidates(i)) = 0 Then Exit Function
                If Len(candidates(i)) = 1 Then
                    board(i) = CInt(candidates(i))
                    placed = True
                    Exit For
                End If
            Else
                candidates(i) = ""
            End If
        Next
        If emptyCount = 0 Then
            SolvableWithSingles = True
            Exit Function
        End If

        If Not placed Then
            For unit = 0 To 26
                For digit = 1 To 9
                    found = 0
                    For position = 0 To 8
                        Select Case unit
                            Case 0 To 8
                                cell = unit * 9 + position
                            Case 9 To 17
                                cell = position * 9 + unit - 9
                            Case Else
                                cell = ((unit - 18) \ 3) * 27 + _
                                       ((unit - 18) Mod 3) * 3 + _
                                       (position \ 3) * 9 + position Mod 3
                        End Select
                        If InStr(1, candidates(cell), CStr(digit)) > 0 Then
                            found = found + 1
                            foundCell = cell
                        End If
                    Next
                    If found = 1 Then
                        board(foundCell) = digit
                        placed = True
                        Exit For
                    End If
                Next
                If placed Then Exit For
            Next
        End If
        If Not placed Then Exit Function
    Loop
End Function

Private Function PuzzleCandidates(board() As Integer, ByVal cell As Integer) As String
    Dim reserved(1 To 9) As Boolean
    Dim row As Integer, col As Integer, boxStart As Integer
    Dim i As Integer, j As Integer, value As Integer

    row = cell \ 9
    col = cell Mod 9
    boxStart = (row \ 3) * 27 + (col \ 3) * 3
    For i = 0 To 8
        value = board(row * 9 + i)
        If value <> 0 Then reserved(value) = True
        value = board(i * 9 + col)
        If value <> 0 Then reserved(value) = True
        value = board(boxStart + (i \ 3) * 9 + i Mod 3)
        If value <> 0 Then reserved(value) = True
    Next
    For j = 1 To 9
        If Not reserved(j) Then PuzzleCandidates = PuzzleCandidates & CStr(j)
    Next
End Function

