Option Explicit

Sub CreateFlatSchedulesForBothGroups_Final()
    Call ProcessGroupFinal(3, 4, "125")
    Call ProcessGroupFinal(5, 6, "126")
End Sub

Sub ProcessGroupFinal(ByVal colMain As Integer, ByVal colRoom As Integer, ByVal groupName As String)
    Dim wsSource As Worksheet, wsDest As Worksheet
    Dim lastRow As Long, i As Long, destRow As Long
    Dim currentDay As String
    
    Dim startRow As Long, endRow As Long, foundStart As Boolean
    Dim valB As String, valMain As String, cellA As String
    Dim pairRow As Long, pairNum As Integer
    Dim num As Integer, k As Long, j As Long
    Dim rawItems As Collection
    Dim subject As String, teacher As String, room As String
    Dim vItem As Variant
    Dim txt As String
    Dim aud As String

    Set wsSource = ThisWorkbook.Sheets("Лист1")
    
    On Error Resume Next
    Set wsDest = ThisWorkbook.Sheets("Расписание_" & groupName)
    If wsDest Is Nothing Then
        Set wsDest = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        wsDest.Name = "Расписание_" & groupName
    Else
        wsDest.Cells.Clear
    End If
    On Error GoTo 0

    destRow = 1
    wsDest.Cells(destRow, 1) = "Day"
    wsDest.Cells(destRow, 2) = "PairNum"
    wsDest.Cells(destRow, 3) = "Info"
    destRow = destRow + 1

    lastRow = wsSource.Cells(wsSource.Rows.Count, 1).End(xlUp).Row
    If lastRow > 300 Then lastRow = 300

    i = 1
    Do While i <= lastRow
        cellA = Trim(wsSource.Cells(i, 1).Value & "")
        
        If cellA = "Понедельник" Or cellA = "Вторник" Or cellA = "Среда" Or _
           cellA = "Четверг" Or cellA = "Пятница" Or cellA = "Суббота" Then
            currentDay = cellA
            i = i + 1
            GoTo NextIteration
        End If
        
        foundStart = False
        For j = i To i + 10
            If j > lastRow Then Exit For
            valB = Trim(wsSource.Cells(j, 2).Value & "")
            valMain = Trim(wsSource.Cells(j, colMain).Value & "")
            If IsTimeString(valB) Then
                startRow = j
                foundStart = True
                Exit For
            End If
            If valB = "" And valMain <> "" Then
                If Not IsDateMarker(valMain) Then
                    startRow = j
                    foundStart = True
                    Exit For
                End If
            End If
        Next j
        If Not foundStart Then
            i = i + 1
            GoTo NextIteration
        End If
        
        pairRow = 0
        For k = startRow To startRow + 10
            If k > lastRow Then Exit For
            valB = Trim(wsSource.Cells(k, 2).Value & "")
            valMain = Trim(wsSource.Cells(k, colMain).Value & "")
            
            If IsNumeric(valB) And InStr(valB, ".") = 0 Then
                num = CInt(valB)
                If num >= 1 And num <= 6 Then
                    pairNum = num
                    pairRow = k
                    Exit For
                End If
            End If
            
            If ExtractPairNumberFromText(valMain) <> 0 Then
                pairNum = ExtractPairNumberFromText(valMain)
                pairRow = k
                Exit For
            End If
        Next k
        If pairRow = 0 Then
            i = startRow + 1
            GoTo NextIteration
        End If
        
        endRow = lastRow + 1
        For k = startRow + 1 To lastRow
            cellA = Trim(wsSource.Cells(k, 1).Value & "")
            If cellA = "Понедельник" Or cellA = "Вторник" Or cellA = "Среда" Or _
               cellA = "Четверг" Or cellA = "Пятница" Or cellA = "Суббота" Then
                endRow = k
                Exit For
            End If
            valB = Trim(wsSource.Cells(k, 2).Value & "")
            valMain = Trim(wsSource.Cells(k, colMain).Value & "")
            If IsTimeString(valB) Then
                endRow = k
                Exit For
            End If
            If valB = "" And valMain <> "" Then
                If Not IsDateMarker(valMain) Then
                    endRow = k
                    Exit For
                End If
            End If
        Next k
        
        Set rawItems = New Collection
        For k = startRow To endRow - 1
            txt = Trim(wsSource.Cells(k, colMain).Value & "")
            If txt <> "" Then
                If Not IsDateMarker(txt) Then
                    rawItems.Add txt
                End If
            End If
            txt = Trim(wsSource.Cells(k, colRoom).Value & "")
            If txt <> "" Then
                If Not IsDateMarker(txt) Then
                    rawItems.Add txt
                End If
            End If
        Next k
        
        subject = "": teacher = "": room = ""
        For Each vItem In rawItems
            txt = CStr(vItem)
            If IsAudience(txt) Then
                If room = "" Then room = txt
            ElseIf IsTeacher(txt) Then
                If teacher = "" Then teacher = txt
            Else
                subject = subject & " " & txt
            End If
        Next vItem
        subject = Trim(subject)
        
        If subject = "" And teacher <> "" And Not IsTeacher(teacher) Then
            subject = teacher
            teacher = ""
        End If
        
        If teacher <> "" And room = "" Then
            aud = ExtractAudienceFromString(teacher)
            If aud <> "" Then
                room = aud
                teacher = Replace(teacher, aud, "")
                teacher = Trim(teacher)
                If Right(teacher, 1) = "," Then teacher = Left(teacher, Len(teacher) - 1)
                teacher = Trim(teacher)
            End If
        End If
        
        txt = ""
        If subject <> "" Then txt = subject
        If teacher <> "" Then txt = txt & " | " & teacher
        If room <> "" Then txt = txt & " | " & room
        
        If txt <> "" Then
            wsDest.Cells(destRow, 1) = currentDay
            wsDest.Cells(destRow, 2) = pairNum
            wsDest.Cells(destRow, 3) = txt
            destRow = destRow + 1
        End If
        
        i = endRow
NextIteration:
    Loop
    
    MsgBox "Группа " & groupName & ": добавлено записей " & (destRow - 2)
End Sub

Private Function IsTimeString(s As String) As Boolean
    IsTimeString = (Len(s) = 5 And Mid(s, 3, 1) = "." And IsNumeric(Left(s, 2)) And IsNumeric(Right(s, 2)))
End Function

Private Function IsDateMarker(s As String) As Boolean
    Dim tempStr As String
    If Len(s) = 5 And Mid(s, 3, 1) = "." And IsNumeric(Left(s, 2)) And IsNumeric(Right(s, 2)) Then
        IsDateMarker = True
        Exit Function
    End If
    tempStr = LCase(Trim(s))
    If Left(tempStr, 2) = "с " Or Left(tempStr, 2) = "c " Or tempStr = "с" Or tempStr = "c" Then
        IsDateMarker = True
        Exit Function
    End If
    IsDateMarker = False
End Function

Private Function ExtractPairNumberFromText(s As String) As Integer
    Dim patternStart As Integer, numPart As String
    patternStart = InStr(1, s, "пара", vbTextCompare)
    If patternStart > 0 Then
        numPart = Trim(Left(s, patternStart - 1))
        If IsNumeric(numPart) Then
            ExtractPairNumberFromText = CInt(numPart)
            Exit Function
        End If
    End If
    ExtractPairNumberFromText = 0
End Function

Private Function IsAudience(s As String) As Boolean
    Dim i As Integer, charCount As Integer, hasLetter As Boolean
    s = Trim(s)
    charCount = Len(s)
    If charCount >= 3 And charCount <= 5 Then
        hasLetter = False
        For i = 1 To charCount
            If Mid(s, i, 1) Like "[а-яА-Я]" Then hasLetter = True
        Next i
        If hasLetter Then
            If (charCount >= 4 And IsNumeric(Left(s, 1)) And Not IsNumeric(Mid(s, 2, 1)) And IsNumeric(Right(s, charCount - 2))) Or _
               (charCount >= 5 And IsNumeric(Left(s, 2)) And Not IsNumeric(Mid(s, 3, 1)) And IsNumeric(Right(s, charCount - 3))) Then
                IsAudience = True
            End If
        Else
            If IsNumeric(s) Then IsAudience = True
        End If
    End If
End Function

Private Function IsTeacher(s As String) As Boolean
    If s Like "*[А-ЯЁ].[А-ЯЁ].*" Then
        IsTeacher = True
        Exit Function
    End If
    If InStr(1, s, "доцент", vbTextCompare) > 0 Or _
       InStr(1, s, "профессор", vbTextCompare) > 0 Or _
       InStr(1, s, "ст.преп", vbTextCompare) > 0 Or _
       InStr(1, s, "преп", vbTextCompare) > 0 Or _
       InStr(1, s, "проф", vbTextCompare) > 0 Then
        IsTeacher = True
        Exit Function
    End If
    IsTeacher = False
End Function

Private Function ExtractAudienceFromString(s As String) As String
    Dim i As Integer, j As Integer, candidate As String
    s = Trim(s)
    For i = 1 To Len(s)
        If IsNumeric(Mid(s, i, 1)) Then
            For j = i To Len(s)
                If Not IsNumeric(Mid(s, j, 1)) And Not (Mid(s, j, 1) Like "[а-яА-Я]") Then
                    Exit For
                End If
            Next j
            candidate = Trim(Mid(s, i, j - i))
            If IsAudience(candidate) Then
                ExtractAudienceFromString = candidate
                Exit Function
            End If
            i = j
        End If
    Next i
    ExtractAudienceFromString = ""
End Function
