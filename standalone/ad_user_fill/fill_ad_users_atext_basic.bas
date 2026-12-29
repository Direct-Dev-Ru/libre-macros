Option VBASupport 1
Option Explicit
Option Base 0

Sub FillFirstTableFromActiveDirectory_Atext()
    Dim document As Object
    Dim tables As Object
    Dim table As Object
    Dim candidates As Variant
    Dim selectedUser As Variant
    Dim rowIndex As Long
    Dim rowCount As Long
    Dim headerRow As Long
    Dim dataStartRow As Long
    Dim serialNumber As Long
    Dim candidateCount As Long
    Dim candidateIndex As Long
    Dim fullName As String
    Dim currentStage As String
    Dim currentRow As Long
    Dim answer As Integer
    Dim updatedCount As Long
    Dim notFoundCount As Long
    Dim skippedCount As Long
    Dim aborted As Boolean
    Dim summary As String

    On Error GoTo Failed
    currentStage = "получение активного документа"
    document = ThisComponent
    tables = document.getTextTables()
    If tables.getCount() = 0 Then
        MsgBox "В документе нет таблиц.", 48, "Заполнение из Active Directory"
        Exit Sub
    End If

    currentStage = "доступ к первой таблице"
    table = tables.getByIndex(0)
    rowCount = table.getRows().getCount()

    currentStage = "поиск строки-маркера с числами 1, 2, 3, 4, 5, 6"
    headerRow = ADU_FindHeaderRow_Atext(table, rowCount)
    If headerRow = 0 Then
        MsgBox "Не найдена строка, в первых шести ячейках которой указаны 1, 2, 3, 4, 5, 6." & Chr(10) & _
               "Проверьте первую таблицу документа.", 48, "Заполнение из Active Directory"
        Exit Sub
    End If

    dataStartRow = headerRow + 1
    If dataStartRow > rowCount Then
        MsgBox "После строки-маркера нет строк с данными.", 64, "Заполнение из Active Directory"
        Exit Sub
    End If
    If Not ADU_RowHasSevenCells_Atext(table, dataStartRow) Then
        MsgBox "В первой строке данных должно быть не менее 7 отдельных ячеек." & Chr(10) & _
               "Проверьте объединенные ячейки и структуру таблицы.", 48, "Заполнение из Active Directory"
        Exit Sub
    End If

    serialNumber = 0
    For rowIndex = dataStartRow To rowCount
        currentRow = rowIndex
        currentStage = "чтение ФИО из второй колонки"
        fullName = ADU_CellText_Atext(table, rowIndex, 2)
        If Len(fullName) = 0 Then GoTo ContinueRow

        currentStage = "поиск ФИО в Active Directory"
        candidates = ADU_FindUsers_Atext(fullName)
        If IsEmpty(candidates) Then
            notFoundCount = notFoundCount + 1
            GoTo ContinueRow
        End If
        candidateCount = UBound(candidates) + 1

        If candidateCount = 1 Then
            selectedUser = candidates(0)
        Else
            selectedUser = Empty
            For candidateIndex = 0 To candidateCount - 1
                currentStage = "выбор учетной записи AD"
                answer = MsgBox( _
                    "Найдено несколько учетных записей (" & CStr(candidateIndex + 1) & " из " & CStr(candidateCount) & ")." & Chr(10) & Chr(10) & _
                    ADU_UserSummary_Atext(candidates(candidateIndex)) & Chr(10) & Chr(10) & _
                    "Да — выбрать эту запись; Нет — показать следующую; Отмена — прервать макрос.", _
                    3 + 32 + 256, "Выбор учетной записи AD")
                If answer = 6 Then
                    selectedUser = candidates(candidateIndex)
                    Exit For
                ElseIf answer = 2 Then
                    aborted = True
                    Exit For
                End If
            Next candidateIndex
            If aborted Then Exit For
            If IsEmpty(selectedUser) Then
                skippedCount = skippedCount + 1
                GoTo ContinueRow
            End If
        End If

        currentStage = "проверка уже заполненных колонок 3–7"
        If ADU_HasOutputData_Atext(table, rowIndex) Then
            answer = MsgBox( _
                "В строке " & CStr(rowIndex) & " уже заполнены данные в колонках 3–7." & Chr(10) & _
                "Заменить их данными Active Directory для «" & fullName & "»?", _
                3 + 32 + 256, "Подтверждение замены")
            If answer = 2 Then
                aborted = True
                Exit For
            ElseIf answer <> 6 Then
                skippedCount = skippedCount + 1
                GoTo ContinueRow
            End If
        End If

        currentStage = "запись результата в таблицу"
        serialNumber = serialNumber + 1
        ADU_WriteUser_Atext table, rowIndex, serialNumber, selectedUser
        updatedCount = updatedCount + 1

ContinueRow:
    Next rowIndex

    summary = "Обновлено строк: " & CStr(updatedCount) & Chr(10) & _
              "ФИО не найдены: " & CStr(notFoundCount) & Chr(10) & _
              "Пропущено: " & CStr(skippedCount)
    If aborted Then summary = summary & Chr(10) & "Работа макроса остановлена пользователем."
    MsgBox summary, 64, "Заполнение из Active Directory"
    Exit Sub

Failed:
    MsgBox "Не удалось выполнить поиск или заполнить таблицу." & Chr(10) & _
           "Этап: " & currentStage & Chr(10) & _
           IIf(currentRow > 0, "Строка таблицы: " & CStr(currentRow) & Chr(10), "") & _
           "Ошибка " & CStr(Err) & ": " & Error$, _
           16, "Заполнение из Active Directory"
End Sub

Private Function ADU_FindHeaderRow_Atext(ByVal table As Object, ByVal rowCount As Long) As Long
    Dim rowIndex As Long

    For rowIndex = 1 To rowCount
        If ADU_RowMatchesHeader_Atext(table, rowIndex) Then
            ADU_FindHeaderRow_Atext = rowIndex
            Exit Function
        End If
    Next rowIndex
End Function

Private Function ADU_RowMatchesHeader_Atext(ByVal table As Object, ByVal rowIndex As Long) As Boolean
    Dim columnIndex As Long

    On Error GoTo NotHeader
    For columnIndex = 1 To 6
        If ADU_CellText_Atext(table, rowIndex, columnIndex) <> CStr(columnIndex) Then Exit Function
    Next columnIndex
    ADU_RowMatchesHeader_Atext = True
    Exit Function

NotHeader:
    ADU_RowMatchesHeader_Atext = False
End Function

Private Function ADU_RowHasSevenCells_Atext(ByVal table As Object, ByVal rowIndex As Long) As Boolean
    Dim cell As Object

    On Error GoTo NotEnoughCells
    cell = table.getCellByPosition(6, rowIndex - 1)
    ADU_RowHasSevenCells_Atext = True
    Exit Function

NotEnoughCells:
    ADU_RowHasSevenCells_Atext = False
End Function

Private Function ADU_FindUsers_Atext(ByVal fullName As String) As Variant
    Dim rootDSE As Object
    Dim connection As Object
    Dim command As Object
    Dim recordset As Object
    Dim namingContext As String
    Dim query As String
    Dim candidates() As Variant
    Dim candidateCount As Long

    rootDSE = GetObject("LDAP://RootDSE")
    namingContext = CStr(rootDSE.Get("defaultNamingContext"))

    connection = CreateObject("ADODB.Connection")
    connection.Provider = "ADsDSOObject"
    connection.CommandTimeout = 30
    connection.Open "Active Directory Provider"

    command = CreateObject("ADODB.Command")
    command.ActiveConnection = connection
    command.Properties.Item("Page Size") = 500
    query = "<LDAP://" & namingContext & ">;" & _
            "(&(objectCategory=person)(objectClass=user)(displayName=" & ADU_EscapeLDAP_Atext(fullName) & "));" & _
            "displayName,title,department,company,mail,physicalDeliveryOfficeName,telephoneNumber,sAMAccountName,userPrincipalName;subtree"
    command.CommandText = query

    recordset = command.Execute
    Do Until recordset.EOF
        If candidateCount = 0 Then
            ReDim candidates(0)
        Else
            ReDim Preserve candidates(candidateCount)
        End If
        candidates(candidateCount) = Array( _
            ADU_FieldText_Atext(recordset, "displayName"), _
            ADU_FieldText_Atext(recordset, "title"), _
            ADU_FieldText_Atext(recordset, "department"), _
            ADU_FieldText_Atext(recordset, "company"), _
            ADU_FieldText_Atext(recordset, "mail"), _
            ADU_FieldText_Atext(recordset, "physicalDeliveryOfficeName"), _
            ADU_FieldText_Atext(recordset, "telephoneNumber"), _
            ADU_FieldText_Atext(recordset, "sAMAccountName"), _
            ADU_FieldText_Atext(recordset, "userPrincipalName"))
        candidateCount = candidateCount + 1
        recordset.MoveNext
    Loop

    recordset.Close
    connection.Close
    If candidateCount = 0 Then
        ADU_FindUsers_Atext = Empty
    Else
        ADU_FindUsers_Atext = candidates
    End If
End Function

Private Function ADU_EscapeLDAP_Atext(ByVal value As String) As String
    Dim i As Long
    Dim character As String
    Dim escaped As String

    For i = 1 To Len(value)
        character = Mid(value, i, 1)
        Select Case character
            Case Chr(0): escaped = escaped & "\00"
            Case "(": escaped = escaped & "\28"
            Case ")": escaped = escaped & "\29"
            Case "*": escaped = escaped & "\2a"
            Case "\": escaped = escaped & "\5c"
            Case Else: escaped = escaped & character
        End Select
    Next i
    ADU_EscapeLDAP_Atext = escaped
End Function

Private Function ADU_FieldText_Atext(ByVal recordset As Object, ByVal fieldName As String) As String
    Dim value As Variant

    value = recordset.Fields.Item(fieldName).Value
    If IsNull(value) Or IsEmpty(value) Then
        ADU_FieldText_Atext = ""
    Else
        ADU_FieldText_Atext = Trim(CStr(value))
    End If
End Function

Private Function ADU_CellText_Atext(ByVal table As Object, ByVal rowIndex As Long, ByVal columnIndex As Long) As String
    Dim cell As Object

    cell = table.getCellByPosition(columnIndex - 1, rowIndex - 1)
    ADU_CellText_Atext = Trim(CStr(cell.String))
End Function

Private Function ADU_HasOutputData_Atext(ByVal table As Object, ByVal rowIndex As Long) As Boolean
    Dim columnIndex As Long

    For columnIndex = 3 To 7
        If Len(ADU_CellText_Atext(table, rowIndex, columnIndex)) > 0 Then
            ADU_HasOutputData_Atext = True
            Exit Function
        End If
    Next columnIndex
End Function

Private Function ADU_UserSummary_Atext(ByVal userInfo As Variant) As String
    ADU_UserSummary_Atext = _
        "ФИО: " & CStr(userInfo(0)) & Chr(10) & _
        "Должность: " & CStr(userInfo(1)) & Chr(10) & _
        "Подразделение: " & CStr(userInfo(2)) & Chr(10) & _
        "Организация: " & CStr(userInfo(3)) & Chr(10) & _
        "Email: " & CStr(userInfo(4)) & Chr(10) & _
        "Кабинет: " & CStr(userInfo(5)) & Chr(10) & _
        "Телефон: " & CStr(userInfo(6)) & Chr(10) & _
        "Учетная запись: " & CStr(userInfo(7)) & Chr(10) & _
        "UPN: " & CStr(userInfo(8))
End Function

Private Function ADU_ContactText_Atext(ByVal userInfo As Variant) As String
    Dim value As String

    If Len(CStr(userInfo(4))) > 0 Then value = "Email: " & CStr(userInfo(4))
    If Len(CStr(userInfo(5))) > 0 Then value = ADU_AppendPart_Atext(value, "Кабинет: " & CStr(userInfo(5)))
    If Len(CStr(userInfo(6))) > 0 Then value = ADU_AppendPart_Atext(value, "Телефон: " & CStr(userInfo(6)))
    ADU_ContactText_Atext = value
End Function

Private Function ADU_AppendPart_Atext(ByVal currentValue As String, ByVal part As String) As String
    If Len(currentValue) = 0 Then
        ADU_AppendPart_Atext = part
    Else
        ADU_AppendPart_Atext = currentValue & "; " & part
    End If
End Function

Private Sub ADU_WriteUser_Atext(ByVal table As Object, ByVal rowIndex As Long, ByVal serialNumber As Long, ByVal userInfo As Variant)
    table.getCellByPosition(0, rowIndex - 1).String = CStr(serialNumber)
    table.getCellByPosition(2, rowIndex - 1).String = CStr(userInfo(1))
    table.getCellByPosition(3, rowIndex - 1).String = CStr(userInfo(2))
    table.getCellByPosition(4, rowIndex - 1).String = CStr(userInfo(3))
    table.getCellByPosition(5, rowIndex - 1).String = ADU_ContactText_Atext(userInfo)
    table.getCellByPosition(6, rowIndex - 1).String = CStr(userInfo(7))
End Sub
