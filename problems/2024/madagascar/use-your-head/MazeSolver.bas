Attribute VB_Name = "MazeSolver"
Option Explicit

' Diagonal rule: 0 = orthogonal only, 1 = any diagonal to an open cell,
' 2 = reject diagonals with two closed side cells, 3 = both sides must be open.
Public Function MazeSolve(ByVal board As Range, ByVal wallSample As Range, _
                          ByVal startCell As Range, ByVal exitCell As Range, _
                          Optional ByVal removed As String = "", _
                          Optional ByVal added As String = "", _
                          Optional ByVal keyAddress As String = "", _
                          Optional ByVal useHammer As Boolean = False, _
                          Optional ByVal diagonalRule As Long = 0) As Variant
    On Error GoTo InvalidInput

    Dim width As Long, height As Long, total As Long
    Dim startIndex As Long, exitIndex As Long, keyIndex As Long
    Dim index As Long, wallColor As Long, target As Range
    Dim initialWalls() As Boolean, walls() As Boolean, addedWalls() As Boolean
    Dim address As Variant
    Dim distance As Long, secondLeg As Long, bestDistance As Long
    Dim bestWalls As String, wallAddress As String

    If diagonalRule < 0 Or diagonalRule > 3 Then GoTo InvalidInput
    width = board.Columns.Count
    height = board.Rows.Count
    total = width * height
    startIndex = BoardIndex(board, startCell)
    exitIndex = BoardIndex(board, exitCell)
    If startIndex = 0 Or exitIndex = 0 Then GoTo InvalidInput

    ReDim initialWalls(1 To total)
    ReDim walls(1 To total)
    ReDim addedWalls(1 To total)
    wallColor = wallSample.Interior.Color
    For index = 1 To total
        Set target = board.Cells((index - 1) \ width + 1, (index - 1) Mod width + 1)
        initialWalls(index) = (target.Interior.Color = wallColor)
        walls(index) = initialWalls(index)
    Next index

    If Len(Trim$(removed)) > 0 Then
        For Each address In Split(removed, ",")
            index = AddressIndex(board, CStr(address))
            If index = 0 Then GoTo InvalidInput
            walls(index) = False
        Next address
    End If
    If Len(Trim$(added)) > 0 Then
        For Each address In Split(added, ",")
            index = AddressIndex(board, CStr(address))
            If index = 0 Then GoTo InvalidInput
            walls(index) = True
            addedWalls(index) = True
        Next address
    End If

    If useHammer Then
        bestDistance = total + 1
        For index = 1 To total
            If initialWalls(index) And walls(index) And Not addedWalls(index) Then
                walls(index) = False
                distance = MazeDistance(walls, width, height, startIndex, exitIndex, diagonalRule)
                walls(index) = True

                If distance >= 0 And distance <= bestDistance Then
                    If distance < bestDistance Then
                        bestDistance = distance
                        bestWalls = ""
                    End If
                    Set target = board.Cells((index - 1) \ width + 1, (index - 1) Mod width + 1)
                    wallAddress = target.Address(False, False)
                    If Len(bestWalls) > 0 Then bestWalls = bestWalls & " / "
                    bestWalls = bestWalls & CStr(distance) & "-" & wallAddress
                End If
            End If
        Next index

        If Len(bestWalls) = 0 Then
            MazeSolve = "Head"
        Else
            MazeSolve = bestWalls
        End If
        Exit Function
    End If

    If Len(Trim$(keyAddress)) > 0 Then
        keyIndex = AddressIndex(board, keyAddress)
        If keyIndex = 0 Then GoTo InvalidInput
        distance = MazeDistance(walls, width, height, startIndex, keyIndex, diagonalRule)
        secondLeg = MazeDistance(walls, width, height, keyIndex, exitIndex, diagonalRule)
        If distance < 0 Or secondLeg < 0 Then
            distance = -1
        Else
            distance = distance + secondLeg
        End If
    Else
        distance = MazeDistance(walls, width, height, startIndex, exitIndex, diagonalRule)
    End If

    If distance = -1 Then
        MazeSolve = CVErr(xlErrNA)
    Else
        MazeSolve = distance
    End If
    Exit Function

InvalidInput:
    MazeSolve = CVErr(xlErrValue)
End Function

Private Function AddressIndex(ByVal board As Range, ByVal address As String) As Long
    Dim target As Range
    Set target = board.Worksheet.Range(Trim$(address))
    AddressIndex = BoardIndex(board, target)
End Function

Private Function BoardIndex(ByVal board As Range, ByVal target As Range) As Long
    Dim relativeRow As Long, relativeCol As Long
    If target.CountLarge <> 1 Then Exit Function
    If Not (target.Worksheet Is board.Worksheet) Then Exit Function
    relativeRow = target.Row - board.Row
    relativeCol = target.Column - board.Column
    If relativeRow < 0 Or relativeRow >= board.Rows.Count Then Exit Function
    If relativeCol < 0 Or relativeCol >= board.Columns.Count Then Exit Function
    BoardIndex = relativeRow * board.Columns.Count + relativeCol + 1
End Function

Private Function MazeDistance(ByRef walls() As Boolean, ByVal width As Long, _
                              ByVal height As Long, ByVal startIndex As Long, _
                              ByVal exitIndex As Long, ByVal diagonalRule As Long) As Long
    Dim distances() As Long, queue() As Long
    Dim head As Long, tail As Long, current As Long, nextIndex As Long
    Dim row As Long, col As Long, nextRow As Long, nextCol As Long
    Dim dr As Long, dc As Long, blockedSides As Long, index As Long

    MazeDistance = -1
    If walls(startIndex) Or walls(exitIndex) Then Exit Function
    ReDim distances(1 To width * height)
    ReDim queue(1 To width * height)
    For index = 1 To width * height
        distances(index) = -1
    Next index
    distances(startIndex) = 0
    head = 1
    tail = 1
    queue(tail) = startIndex

    Do While head <= tail
        current = queue(head)
        head = head + 1
        If current = exitIndex Then
            MazeDistance = distances(current)
            Exit Function
        End If

        row = (current - 1) \ width
        col = (current - 1) Mod width
        For dr = -1 To 1
            For dc = -1 To 1
                nextRow = row + dr
                nextCol = col + dc
                If nextRow < 0 Or nextRow >= height Then GoTo NextDirection
                If nextCol < 0 Or nextCol >= width Then GoTo NextDirection
                If dr <> 0 And dc <> 0 Then
                    If diagonalRule = 0 Then GoTo NextDirection
                    blockedSides = 0
                    If walls(row * width + nextCol + 1) Then blockedSides = blockedSides + 1
                    If walls(nextRow * width + col + 1) Then blockedSides = blockedSides + 1
                    If diagonalRule = 2 And blockedSides = 2 Then GoTo NextDirection
                    If diagonalRule = 3 And blockedSides > 0 Then GoTo NextDirection
                End If

                nextIndex = nextRow * width + nextCol + 1
                If walls(nextIndex) Or distances(nextIndex) >= 0 Then GoTo NextDirection
                tail = tail + 1
                queue(tail) = nextIndex
                distances(nextIndex) = distances(current) + 1
NextDirection:
            Next dc
        Next dr
    Loop
End Function
