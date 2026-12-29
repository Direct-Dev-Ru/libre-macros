Attribute VB_Name = "modADUserFill"
Option Explicit

Public Const ADU_VERSION As String = "1.0.13"
Private Const ADU_REQUEST_ACCESS As Long = 1
Private Const ADU_REQUEST_TERMINATION As Long = 2
Private Const ADU_ACCESS_TEMPLATE_FOLDER As String = "C:\Tmp\Access"
Private Const ADU_TERMINATION_TEMPLATE_FOLDER As String = "C:\Tmp\Termination"
Private Const ADU_DEFAULT_REASON As String = "производственной необходимостью"
Private Const ADU_REASON_NO_UPDATE As String = "[не обновлять]"
Private Const ADU_RUN_STATE_FILE As String = "last_run.txt"
Private Const ADU_CONFIRMER_FILE As String = "confirmer_access.txt"
Private Const ADU_ROLE_CACHE_HEADER As String = "ADUROLECACHE5"
Private Const ADU_RUN_STATE_MINUTES As Long = 15
Private Const ADU_RUN_STATE_HEADER As String = "ADURUNSTATE1"
Private Const ADU_REASON_SHEET_PREFIX As String = "Справочники.Обоснование"
Private Const ADU_REASON_CACHE_HEADER As String = "ADUREASONCACHE1"
Private Const ADU_ROLE_CACHE_ACCESS As String = "roles_access.cache"
Private Const ADU_ROLE_CACHE_TERMINATION As String = "roles_termination.cache"
Private Const ADU_REASON_CACHE_ACCESS As String = "reasons_access.cache"
Private Const ADU_REASON_CACHE_TERMINATION As String = "reasons_termination.cache"
Private Const ADU_DEPARTMENT_SHEET_PREFIX As String = "Справочники.Подразделения"
Private Const ADU_ABBREVIATION_SHEET_PREFIX As String = "Справочники.Сокращения"
Private Const ADU_REFERENCE_CACHE_HEADER As String = "ADUREFCACHE1"
Private Const ADU_DEFAULT_DOMAIN As String = "tn.tngrp.ru"

Private gAduPickerTemplates As Collection
Private gAduPickerTemplateNames As Collection
Private gAduPickerReasonOptions As Object
Private gAduPickerSettingsFolder As String
Private gAduPickerTemplateFolder As String
Private gAduPickerRequestType As Long
Private gAduPickerRoleTargetFound As Boolean
Private gAduPickerEmployeeTargetFound As Boolean

Public Sub FillFirstTableFromActiveDirectory()
    Dim doc As Document
    Dim tbl As Table
    Dim roleTable As Table
    Dim requestType As Long
    Dim employeeColumns As Long
    Dim roleColumns As Long
    Dim employeeHeaderRow As Long
    Dim roleHeaderRow As Long
    Dim rowIndex As Long
    Dim serialNumber As Long
    Dim fullName As String
    Dim users As Collection
    Dim selectedUser As Variant
    Dim employeeNames As Collection
    Dim employeeFilePath As String
    Dim nameIndex As Long
    Dim contactText As String
    Dim accountText As String
    Dim abortRun As Boolean
    Dim updatedCount As Long
    Dim notFoundCount As Long
    Dim skippedCount As Long
    Dim invalidNameCount As Long
    Dim currentStage As String
    Dim currentRow As Long
    Dim failureNumber As Long
    Dim failureText As String
    Dim templateStatus As String
    Dim adStatus As String
    Dim stoppedByUser As Boolean
    Dim fillFromAD As Boolean
    Dim replaceExisting As Boolean
    Dim roleTargetFound As Boolean
    Dim employeeTargetFound As Boolean
    Dim templateFolder As String
    Dim templateNames As Collection
    Dim templates As Collection
    Dim selectedTemplateIndex As Long
    Dim selectedTemplate As Object
    Dim appendRoles As Boolean
    Dim generateContents As Boolean
    Dim executorStatus As String
    Dim basisRow As Long
    Dim basisText As String
    Dim basisStatus As String
    Dim settingsFolder As String
    Dim reasonOptions As Object
    Dim departmentMap As Object
    Dim abbreviationMap As Object
    Dim filterDisabled As Boolean
    Dim confirmerText As String
    Dim confirmerStatus As String
    Dim contentsText As String

    On Error GoTo Failed

    currentStage = "проверка активного документа"
    If Documents.Count = 0 Then
        MsgBox "Нет открытого документа.", vbExclamation, "Заполнение заявки"
        Exit Sub
    End If

    Set doc = ActiveDocument
    If doc.Tables.Count = 0 Then
        MsgBox "В документе нет таблиц.", vbExclamation, "Заполнение заявки"
        Exit Sub
    End If

    currentStage = "определение типа заявки по первой таблице"
    Set tbl = doc.Tables(1)
    requestType = ADU_DetectRequestType(tbl)
    If requestType = 0 Then
        MsgBox "Не удалось определить тип заявки. В одной из первых пяти строк первой таблицы " & _
               "должно быть название «Заявка на предоставление доступа...» или " & _
               "«Заявка на прекращение доступа...». Макрос остановлен.", _
               vbExclamation, "Заполнение заявки"
        Exit Sub
    End If

    basisRow = ADU_FindReasonRow(tbl)

    If requestType = ADU_REQUEST_TERMINATION Then
        employeeColumns = 7
        roleColumns = 2
        templateFolder = ADU_TERMINATION_TEMPLATE_FOLDER
    Else
        employeeColumns = 6
        roleColumns = 5
        templateFolder = ADU_ACCESS_TEMPLATE_FOLDER
    End If

    currentStage = "загрузка настроек пользователя"
    settingsFolder = ADU_EnsureAppDataFolder()
    Set reasonOptions = ADU_LoadReasonOptions(settingsFolder, templateFolder, requestType)

    currentStage = "поиск строки-маркера сотрудников"
    employeeHeaderRow = ADU_FindNumberHeader(tbl, employeeColumns)
    employeeTargetFound = (employeeHeaderRow > 0)

    currentStage = "поиск таблицы ролей"
    roleTargetFound = ADU_FindRoleTable(doc, roleColumns, 2, roleTable, roleHeaderRow)
    currentStage = "загрузка списка шаблонов ролей"
    Set templates = ADU_ListExcelTemplates(templateFolder, roleColumns, settingsFolder, templateNames)
    If Not roleTargetFound Or Not employeeTargetFound Then
        failureText = "Формат заявки не удовлетворяет предварительным условиям."
        If Not roleTargetFound Then
            failureText = failureText & vbCrLf & "Не найдена таблица ролей с подходящей строкой-маркером."
        End If
        If Not employeeTargetFound Then
            failureText = failureText & vbCrLf & "Не найдена строка-маркер сотрудников с числами от 1 до " & _
                          CStr(employeeColumns) & " в соответствующем количестве колонок."
        End If
        If Not roleTargetFound Then
            failureText = failureText & vbCrLf & "Каталог шаблонов будет показан для проверки, применить роли нельзя."
        End If
        MsgBox failureText, vbExclamation, "Проверка формата заявки"
    End If

    currentStage = "выбор параметров обработки"
    If Not ADU_ShowRunOptions(settingsFolder, templateFolder, templateNames, templates, reasonOptions, _
                              requestType, roleTargetFound, employeeTargetFound, fillFromAD, replaceExisting, _
                              appendRoles, generateContents, filterDisabled, employeeFilePath, _
                              selectedTemplateIndex, basisText, confirmerText) Then Exit Sub

    If Not employeeTargetFound Then
        MsgBox "Обработка остановлена: в первой таблице нет корректного маркера сотрудников. " & _
               "Данные заявки не изменены.", vbExclamation, "Заполнение заявки"
        Exit Sub
    End If

    If Len(employeeFilePath) > 0 Then
        currentStage = "загрузка ФИО из текстового файла"
        Set employeeNames = ADU_LoadEmployeeNames(employeeFilePath)
        replaceExisting = True
        adStatus = "Список пользователей загружен из файла: " & CStr(employeeNames.Count) & " ФИО."
    End If
    If Not employeeNames Is Nothing Then
        currentStage = "синхронизация строк сотрудников по файлу"
        ADU_ApplyEmployeeNames tbl, employeeHeaderRow, employeeColumns, employeeNames
    End If

    If StrComp(Trim$(basisText), ADU_REASON_NO_UPDATE, vbTextCompare) = 0 Then
        basisStatus = "Основание заявки не изменялось."
    ElseIf Len(Trim$(basisText)) > 0 Then
        If reasonOptions.Exists(Trim$(basisText)) Then
            basisText = CStr(reasonOptions(Trim$(basisText)))
        End If
        If basisRow > 0 Then
            ADU_SetCellText tbl, basisRow, 2, Trim$(basisText)
            basisStatus = "Основание заявки заполнено."
        Else
            basisStatus = "Строка основания «в связи…» не найдена в первых пяти строках первой таблицы."
        End If
    End If

    If fillFromAD Then
        If employeeNames Is Nothing Then
            adStatus = "Заполнение пользователей из AD включено."
        Else
            adStatus = "Загружено ФИО из файла: " & CStr(employeeNames.Count) & ". Выполнено обогащение из AD."
        End If
        currentStage = "загрузка справочника подразделений"
        Set departmentMap = ADU_LoadReferenceMap( _
            settingsFolder, templateFolder, requestType, ADU_DEPARTMENT_SHEET_PREFIX, "departments")
        currentStage = "обработка блока сотрудников"
        If Not employeeNames Is Nothing Then
            For rowIndex = employeeHeaderRow + 1 To employeeHeaderRow + employeeNames.Count
                ADU_SetCellText tbl, rowIndex, 1, ""
            Next rowIndex
        End If
        serialNumber = 0
        For rowIndex = employeeHeaderRow + 1 To tbl.Rows.Count
            currentRow = rowIndex
            If ADU_RowCellCount(tbl, rowIndex) <> employeeColumns Then Exit For

            If Not employeeNames Is Nothing Then
                nameIndex = rowIndex - employeeHeaderRow
                If nameIndex > employeeNames.Count Then Exit For
                fullName = CStr(employeeNames(nameIndex))
            Else
                fullName = ADU_NormalizeFullName(ADU_CellText(tbl, rowIndex, 2))
                If Len(fullName) = 0 Then GoTo ContinueEmployeeRow
            End If
            If Not ADU_IsThreePartName(fullName) Then
                invalidNameCount = invalidNameCount + 1
                GoTo ContinueEmployeeRow
            End If

            If employeeNames Is Nothing And Not replaceExisting _
               And ADU_HasOutputData(tbl, rowIndex, employeeColumns) Then
                skippedCount = skippedCount + 1
                GoTo ContinueEmployeeRow
            End If

            currentStage = "поиск ФИО в Active Directory"
            Set users = ADU_FindUsers(fullName, filterDisabled)
            If users.Count = 0 Then
                notFoundCount = notFoundCount + 1
                GoTo ContinueEmployeeRow
            End If

            If users.Count = 1 Then
                selectedUser = users(1)
            Else
                abortRun = False
                If Not ADU_ChooseUser(users, selectedUser, abortRun) Then
                    If abortRun Then
                        stoppedByUser = True
                        Exit For
                    End If
                    skippedCount = skippedCount + 1
                    GoTo ContinueEmployeeRow
                End If
            End If

            currentStage = "запись результата в строку сотрудников"
            ADU_SetCellText tbl, rowIndex, 2, fullName
            ADU_SetCellText tbl, rowIndex, 3, CStr(selectedUser(1))
            ADU_SetCellText tbl, rowIndex, 4, ADU_ReferenceValue(CStr(selectedUser(2)), departmentMap)
            ADU_SetCellText tbl, rowIndex, 5, CStr(selectedUser(3))
            If employeeColumns = 6 Then
                contactText = ADU_ContactText(selectedUser)
                accountText = ADU_AccountText(selectedUser)
                If Len(accountText) > 0 Then contactText = ADU_AppendPart(contactText, accountText)
                ADU_SetCellText tbl, rowIndex, 6, contactText
            Else
                ADU_SetCellText tbl, rowIndex, 6, ADU_ContactText(selectedUser)
            End If
            If employeeColumns = 7 Then
                ADU_SetCellText tbl, rowIndex, 7, ADU_AccountText(selectedUser)
            End If
            updatedCount = updatedCount + 1

ContinueEmployeeRow:
        Next rowIndex
        currentStage = "удаление пустых строк сотрудников"
        ADU_RemoveEmptyEmployeeRows tbl, employeeHeaderRow, employeeColumns
        serialNumber = 0
        For rowIndex = employeeHeaderRow + 1 To tbl.Rows.Count
            If ADU_RowCellCount(tbl, rowIndex) <> employeeColumns Then Exit For
            If Len(ADU_NormalizeSpaces(ADU_CellText(tbl, rowIndex, 2))) = 0 Then Exit For
            serialNumber = serialNumber + 1
            ADU_SetCellText tbl, rowIndex, 1, CStr(serialNumber)
        Next rowIndex
        currentRow = 0
        If stoppedByUser Then
            templateStatus = "Заполнение ролей пропущено: обработка остановлена пользователем."
            roleTargetFound = ADU_FindRoleTable(doc, roleColumns, 2, roleTable, roleHeaderRow)
            confirmerStatus = ADU_ApplyConfirmerText(doc, roleTable, confirmerText)
            executorStatus = ADU_FillExecutor(doc)
            GoTo ShowSummary
        End If
    ElseIf employeeNames Is Nothing Then
        adStatus = "Заполнение пользователей из AD отключено."
    Else
        adStatus = "Загружено ФИО из файла: " & CStr(employeeNames.Count) & ". Заполнение атрибутов из AD отключено."
    End If

    If Not employeeNames Is Nothing And Not fillFromAD Then
        currentStage = "удаление пустых строк сотрудников"
        ADU_RemoveEmptyEmployeeRows tbl, employeeHeaderRow, employeeColumns
        serialNumber = 0
        For rowIndex = employeeHeaderRow + 1 To tbl.Rows.Count
            If ADU_RowCellCount(tbl, rowIndex) <> employeeColumns Then Exit For
            If Len(ADU_NormalizeSpaces(ADU_CellText(tbl, rowIndex, 2))) = 0 Then Exit For
            serialNumber = serialNumber + 1
            ADU_SetCellText tbl, rowIndex, 1, CStr(serialNumber)
        Next rowIndex
    End If
    currentRow = 0
    currentStage = "повторный поиск таблицы ролей после обработки сотрудников"
    roleTargetFound = ADU_FindRoleTable(doc, roleColumns, 2, roleTable, roleHeaderRow)
    If Not roleTargetFound Then
        templateStatus = "Формат заявки не удовлетворяет предварительным условиям для заполнения ролей; шаблон не применен."
    ElseIf templates.Count = 0 Then
        templateStatus = "Подходящие XLSX-шаблоны не найдены; таблица ролей не изменена."
    ElseIf selectedTemplateIndex = 0 Then
        templateStatus = "Заполнение таблицы ролей пропущено по выбору пользователя."
    Else
        currentStage = "заполнение таблицы ролей"
        Set selectedTemplate = templates(selectedTemplateIndex)
        templateStatus = ADU_ApplyRoleTemplate( _
            roleTable, roleHeaderRow, roleColumns, selectedTemplate, appendRoles)
    End If

    confirmerStatus = ADU_ApplyConfirmerText(doc, roleTable, confirmerText)
    executorStatus = ADU_FillExecutor(doc)

ShowSummary:
    MsgBox adStatus & vbCrLf & _
           "Обновлено строк сотрудников: " & CStr(updatedCount) & vbCrLf & _
           "ФИО не найдены: " & CStr(notFoundCount) & vbCrLf & _
           "Пропущено: " & CStr(skippedCount) & vbCrLf & _
           "ФИО не из трех слов: " & CStr(invalidNameCount) & vbCrLf & _
           basisStatus & IIf(Len(basisStatus) > 0, vbCrLf, "") & _
           executorStatus & IIf(Len(executorStatus) > 0, vbCrLf, "") & _
           confirmerStatus & IIf(Len(confirmerStatus) > 0, vbCrLf, "") & templateStatus, _
           vbInformation, "Заполнение заявки"
    If generateContents And Not stoppedByUser Then
        currentStage = "формирование текста для поля «Содержание»"
        On Error GoTo ContentsFailed
        Set abbreviationMap = ADU_LoadReferenceMap( _
            settingsFolder, templateFolder, requestType, ADU_ABBREVIATION_SHEET_PREFIX, "abbreviations")
        contentsText = ADU_BuildContentsText( _
            requestType, tbl, employeeHeaderRow, employeeColumns, roleTable, roleHeaderRow, _
            roleColumns, abbreviationMap)
        If Len(contentsText) > 0 Then ADU_ShowContentsText contentsText
    End If
    Exit Sub

ContentsFailed:
    failureNumber = Err.Number
    failureText = Err.Description
    MsgBox "Основная обработка завершена, но не удалось показать текст для поля «Содержание»." & vbCrLf & _
           "Ошибка " & CStr(failureNumber) & ": " & failureText, _
           vbExclamation, "Заполнение заявки"
    Exit Sub

Failed:
    failureNumber = Err.Number
    failureText = Err.Description
    MsgBox "Не удалось выполнить обработку заявки." & vbCrLf & _
           "Этап: " & currentStage & vbCrLf & _
           IIf(currentRow > 0, "Строка таблицы: " & CStr(currentRow) & vbCrLf, "") & _
           "Ошибка " & CStr(failureNumber) & ": " & failureText & vbCrLf & vbCrLf & _
           "Проверьте структуру таблиц, пути к шаблонам и подключение к Active Directory.", _
           vbCritical, "Заполнение заявки"
End Sub

Private Function ADU_FindUsers(ByVal fullName As String, ByVal filterDisabled As Boolean) As Collection
    Dim users As New Collection
    Dim rootDSE As Object
    Dim connection As Object
    Dim command As Object
    Dim recordset As Object
    Dim namingContext As String
    Dim query As String
    Dim userInfo As Variant
    Dim failureText As String
    Dim failureNumber As Long

    On Error GoTo Failed

    Set rootDSE = GetObject("LDAP://RootDSE")
    namingContext = CStr(rootDSE.Get("defaultNamingContext"))

    Set connection = CreateObject("ADODB.Connection")
    connection.Provider = "ADsDSOObject"
    connection.CommandTimeout = 30
    connection.Open "Active Directory Provider"

    Set command = CreateObject("ADODB.Command")
    Set command.ActiveConnection = connection
    command.Properties("Page Size") = 500
    query = "<LDAP://" & namingContext & ">;" & _
            "(&(objectCategory=person)(objectClass=user)(displayName=" & ADU_EscapeLDAP(fullName) & ")" & _
            ADU_DisabledFilter(filterDisabled) & ");" & _
            "displayName,title,department,company,mail,physicalDeliveryOfficeName,telephoneNumber,sAMAccountName,userPrincipalName;subtree"
    command.CommandText = query

    Set recordset = command.Execute
    Do Until recordset.EOF
        userInfo = Array( _
            ADU_FieldText(recordset, "displayName"), _
            ADU_FieldText(recordset, "title"), _
            ADU_FieldText(recordset, "department"), _
            ADU_FieldText(recordset, "company"), _
            ADU_FieldText(recordset, "mail"), _
            ADU_FieldText(recordset, "physicalDeliveryOfficeName"), _
            ADU_FieldText(recordset, "telephoneNumber"), _
            ADU_FieldText(recordset, "sAMAccountName"), _
            ADU_FieldText(recordset, "userPrincipalName"))
        users.Add userInfo
        recordset.MoveNext
    Loop

    Set ADU_FindUsers = users
    On Error Resume Next
    recordset.Close
    connection.Close
    Exit Function

Failed:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error Resume Next
    If Not recordset Is Nothing Then recordset.Close
    If Not connection Is Nothing Then connection.Close
    On Error GoTo 0
    Err.Raise failureNumber, "ADU_FindUsers", failureText
End Function

Private Function ADU_FillExecutor(ByVal doc As Document) As String
    Dim currentUserInfo As Variant
    Dim executorTable As Table
    Dim executorText As String
    Dim executorRow As Long
    Dim executorColumn As Long
    Dim failureText As String

    On Error GoTo Failed

    currentUserInfo = ADU_FindCurrentUser()
    If IsEmpty(currentUserInfo) Then
        ADU_FillExecutor = "Исполнитель не найден в Active Directory; строка не заполнена."
        Exit Function
    End If

    executorText = ADU_ExecutorText(currentUserInfo)
    If Len(executorText) = 0 Then
        ADU_FillExecutor = "Не удалось получить ФИО исполнителя из Active Directory; строка не заполнена."
        Exit Function
    End If

    Set executorTable = doc.Tables(doc.Tables.Count)
    executorRow = executorTable.Rows.Count
    executorColumn = ADU_RowCellCount(executorTable, executorRow)
    If executorColumn < 1 Then
        ADU_FillExecutor = "Не удалось определить ячейку исполнителя в последней таблице."
        Exit Function
    End If

    ADU_SetCellText executorTable, executorRow, executorColumn, executorText
    ADU_FillExecutor = "Исполнитель заполнен."
    If Len(CStr(currentUserInfo(4))) = 0 And Len(CStr(currentUserInfo(5))) = 0 Then
        ADU_FillExecutor = ADU_FillExecutor & " Телефон в AD не указан."
    End If
    Exit Function

Failed:
    failureText = Err.Description
    Err.Clear
    ADU_FillExecutor = "Не удалось заполнить исполнителя: " & failureText
End Function

Private Function ADU_FindCurrentUser() As Variant
    Dim accountName As String
    Dim rootDSE As Object
    Dim connection As Object
    Dim command As Object
    Dim recordset As Object
    Dim namingContext As String
    Dim query As String
    Dim failureText As String
    Dim failureNumber As Long

    On Error GoTo Failed

    accountName = Trim$(Environ$("USERNAME"))
    If Len(accountName) = 0 Then Exit Function

    Set rootDSE = GetObject("LDAP://RootDSE")
    namingContext = CStr(rootDSE.Get("defaultNamingContext"))

    Set connection = CreateObject("ADODB.Connection")
    connection.Provider = "ADsDSOObject"
    connection.CommandTimeout = 30
    connection.Open "Active Directory Provider"

    Set command = CreateObject("ADODB.Command")
    Set command.ActiveConnection = connection
    command.Properties("Page Size") = 500
    query = "<LDAP://" & namingContext & ">;" & _
            "(&(objectCategory=person)(objectClass=user)(sAMAccountName=" & ADU_EscapeLDAP(accountName) & "));" & _
                    "displayName,sn,givenName,middleName,telephoneNumber,mobile;subtree"
    command.CommandText = query

    Set recordset = command.Execute
    If Not recordset.EOF Then
        ADU_FindCurrentUser = Array( _
            ADU_FieldText(recordset, "displayName"), _
            ADU_FieldText(recordset, "sn"), _
            ADU_FieldText(recordset, "givenName"), _
            ADU_FieldText(recordset, "middleName"), _
            ADU_FieldText(recordset, "telephoneNumber"), _
            ADU_FieldText(recordset, "mobile"))
    End If

    On Error Resume Next
    recordset.Close
    connection.Close
    Exit Function

Failed:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error Resume Next
    If Not recordset Is Nothing Then recordset.Close
    If Not connection Is Nothing Then connection.Close
    On Error GoTo 0
    Err.Raise failureNumber, "ADU_FindCurrentUser", failureText
End Function

Private Function ADU_ExecutorText(ByVal userInfo As Variant) As String
    Dim displayName As String
    Dim surname As String
    Dim givenName As String
    Dim middleName As String
    Dim telephone As String
    Dim nameParts As Variant
    Dim part As String
    Dim partIndex As Long

    displayName = ADU_NormalizeSpaces(CStr(userInfo(0)))
    surname = ADU_NormalizeSpaces(CStr(userInfo(1)))
    givenName = ADU_NormalizeSpaces(CStr(userInfo(2)))
    middleName = ADU_NormalizeSpaces(CStr(userInfo(3)))
    telephone = ADU_NormalizeSpaces(CStr(userInfo(4)))
    If Len(telephone) = 0 Then telephone = ADU_NormalizeSpaces(CStr(userInfo(5)))

    If Len(displayName) > 0 Then
        nameParts = Split(displayName, " ")
        If Len(surname) = 0 Then surname = CStr(nameParts(0))
        For partIndex = 0 To UBound(nameParts)
            part = CStr(nameParts(partIndex))
            If StrComp(part, surname, vbTextCompare) <> 0 Then
                If Len(givenName) = 0 Then
                    givenName = part
                ElseIf Len(middleName) = 0 And StrComp(part, givenName, vbTextCompare) <> 0 Then
                    middleName = part
                End If
            End If
        Next partIndex
    End If

    If Len(surname) = 0 Or Len(givenName) = 0 Then Exit Function
    ADU_ExecutorText = surname & " " & UCase$(Left$(givenName, 1)) & "."
    If Len(middleName) > 0 Then ADU_ExecutorText = ADU_ExecutorText & UCase$(Left$(middleName, 1)) & "."
    If Len(telephone) > 0 Then ADU_ExecutorText = ADU_ExecutorText & ", тел. " & telephone
End Function

Private Function ADU_BuildContentsText( _
    ByVal requestType As Long, ByVal employeeTable As Table, _
    ByVal employeeHeaderRow As Long, _
    ByVal employeeColumns As Long, ByVal roleTable As Table, _
    ByVal roleHeaderRow As Long, ByVal roleColumns As Long, _
    ByVal abbreviationMap As Object) As String
    Dim systems As New Collection
    Dim names As New Collection
    Dim rowIndex As Long
    Dim personName As String
    Dim systemsText As String
    Dim namesText As String
    Dim heading As String

    If requestType = ADU_REQUEST_ACCESS Then
        heading = "Заявка на предоставление доступа"
    Else
        heading = "Заявка на прекращение доступа"
    End If

    For rowIndex = employeeHeaderRow + 1 To employeeTable.Rows.Count
        If ADU_RowCellCount(employeeTable, rowIndex) <> employeeColumns Then Exit For
        personName = ADU_AbbreviatePersonName(ADU_CellText(employeeTable, rowIndex, 2))
        If Len(personName) = 0 Then Exit For
        ADU_AddUniqueText names, personName
    Next rowIndex

    If roleHeaderRow > 0 Then
        For rowIndex = roleHeaderRow + 1 To roleTable.Rows.Count
            If ADU_RowCellCount(roleTable, rowIndex) <> roleColumns Then Exit For
            ADU_AddUniqueText systems, ADU_AbbreviateSystemName( _
                ADU_CellText(roleTable, rowIndex, 1), abbreviationMap)
        Next rowIndex
    End If

    systemsText = ADU_JoinCollection(systems, ", ")
    namesText = ADU_JoinCollection(names, ", ")
    ADU_BuildContentsText = heading
    If Len(systemsText) > 0 Then ADU_BuildContentsText = ADU_BuildContentsText & " " & systemsText
    If Len(namesText) > 0 Then ADU_BuildContentsText = ADU_BuildContentsText & " для " & namesText
End Function

Private Function ADU_AbbreviatePersonName(ByVal value As String) As String
    Dim parts As Variant
    Dim normalized As String

    normalized = ADU_NormalizeSpaces(value)
    If Len(normalized) = 0 Then Exit Function
    parts = Split(normalized, " ")
    If UBound(parts) >= 2 Then
        ADU_AbbreviatePersonName = CStr(parts(0)) & " " & UCase$(Left$(CStr(parts(1)), 1)) & "." & _
                                   UCase$(Left$(CStr(parts(2)), 1)) & "."
    ElseIf UBound(parts) = 1 Then
        ADU_AbbreviatePersonName = CStr(parts(0)) & " " & UCase$(Left$(CStr(parts(1)), 1)) & "."
    Else
        ADU_AbbreviatePersonName = normalized
    End If
End Function

Private Function ADU_AbbreviateSystemName( _
    ByVal value As String, ByVal abbreviationMap As Object) As String
    Dim key As String
    Dim separatorPosition As Long

    ADU_AbbreviateSystemName = value
    key = ADU_ReferenceKey(value)
    If Len(key) = 0 Then Exit Function
    If abbreviationMap.Exists(key) Then
        ADU_AbbreviateSystemName = CStr(abbreviationMap(key))
        Exit Function
    End If

    separatorPosition = InStr(1, value, "|", vbBinaryCompare)
    If separatorPosition > 0 Then
        ADU_AbbreviateSystemName = Trim$(Left$(value, separatorPosition - 1))
    End If
End Function

Private Sub ADU_AddUniqueText(ByVal values As Collection, ByVal value As String)
    Dim existing As Variant

    value = ADU_NormalizeSpaces(value)
    If Len(value) = 0 Then Exit Sub
    For Each existing In values
        If StrComp(CStr(existing), value, vbTextCompare) = 0 Then Exit Sub
    Next existing
    values.Add value
End Sub

Private Function ADU_JoinCollection(ByVal values As Collection, ByVal separator As String) As String
    Dim i As Long
    For i = 1 To values.Count
        If i > 1 Then ADU_JoinCollection = ADU_JoinCollection & separator
        ADU_JoinCollection = ADU_JoinCollection & CStr(values(i))
    Next i
End Function

Private Sub ADU_ShowContentsText(ByVal contentsText As String)
    Dim contentsForm As Object
    Dim contentsBox As Object
    Dim failureNumber As Long
    Dim failureText As String

    On Error GoTo Failed
    Set contentsForm = VBA.UserForms.Add("frmADUContentsText")
    Set contentsBox = contentsForm.Controls("txtContents")
    contentsBox.Text = contentsText
    contentsForm.Show vbModal
    Unload contentsForm
    Set contentsBox = Nothing
    Set contentsForm = Nothing
    Exit Sub

Failed:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error Resume Next
    If Not contentsForm Is Nothing Then Unload contentsForm
    Set contentsBox = Nothing
    Set contentsForm = Nothing
    On Error GoTo 0
    Err.Raise failureNumber, "ADU_ShowContentsText", failureText
End Sub

Private Function ADU_FindReasonRow(ByVal tbl As Table) As Long
    Dim rowIndex As Long
    Dim rowsToCheck As Long
    Dim reasonLabel As String

    rowsToCheck = tbl.Rows.Count
    If rowsToCheck > 5 Then rowsToCheck = 5
    For rowIndex = 1 To rowsToCheck
        If ADU_RowCellCount(tbl, rowIndex) = 2 Then
            reasonLabel = LCase$(ADU_NormalizeSpaces(ADU_CellText(tbl, rowIndex, 1)))
            If StrComp(Left$(reasonLabel, 7), "в связи", vbTextCompare) = 0 Then
                ADU_FindReasonRow = rowIndex
                Exit Function
            End If
        End If
    Next rowIndex
End Function

Private Function ADU_DetectRequestType(ByVal tbl As Table) As Long
    Dim rowIndex As Long
    Dim rowsToCheck As Long
    Dim heading As String
    Dim accessPrefix As String
    Dim terminationPrefix As String

    accessPrefix = "заявка на предоставление доступа"
    terminationPrefix = "заявка на прекращение доступа"
    rowsToCheck = tbl.Rows.Count
    If rowsToCheck > 5 Then rowsToCheck = 5

    For rowIndex = 1 To rowsToCheck
        If ADU_RowCellCount(tbl, rowIndex) = 1 Then
            heading = ADU_NormalizeSpaces(ADU_CellText(tbl, rowIndex, 1))
            If StrComp(Left$(heading, Len(accessPrefix)), accessPrefix, vbTextCompare) = 0 Then
                ADU_DetectRequestType = ADU_REQUEST_ACCESS
                Exit Function
            End If
            If StrComp(Left$(heading, Len(terminationPrefix)), terminationPrefix, vbTextCompare) = 0 Then
                ADU_DetectRequestType = ADU_REQUEST_TERMINATION
                Exit Function
            End If
        End If
    Next rowIndex
End Function

Private Function ADU_FindNumberHeader(ByVal tbl As Table, ByVal columnCount As Long) As Long
    Dim rowIndex As Long

    For rowIndex = 1 To tbl.Rows.Count
        If ADU_RowMatchesNumberHeader(tbl, rowIndex, columnCount) Then
            ADU_FindNumberHeader = rowIndex
            Exit Function
        End If
    Next rowIndex
End Function

Private Function ADU_RowMatchesNumberHeader(ByVal tbl As Table, ByVal rowIndex As Long, ByVal columnCount As Long) As Boolean
    Dim columnIndex As Long

    On Error GoTo NotHeader
    If ADU_RowCellCount(tbl, rowIndex) <> columnCount Then Exit Function
    For columnIndex = 1 To columnCount
        If ADU_CellText(tbl, rowIndex, columnIndex) <> CStr(columnIndex) Then Exit Function
    Next columnIndex
    ADU_RowMatchesNumberHeader = True
    Exit Function

NotHeader:
    Err.Clear
End Function

Private Function ADU_RowCellCount(ByVal tbl As Table, ByVal rowIndex As Long) As Long
    On Error GoTo CountFailed
    ADU_RowCellCount = tbl.Rows(rowIndex).Cells.Count
    Exit Function

CountFailed:
    ADU_RowCellCount = -1
    Err.Clear
End Function

Private Function ADU_NormalizeFullName(ByVal value As String) As String
    ADU_NormalizeFullName = ADU_NormalizeSpaces(value)
End Function

Private Function ADU_LoadEmployeeNames(ByVal filePath As String) As Collection
    Dim names As New Collection
    Dim fileText As String
    Dim lines As Variant
    Dim fullName As String
    Dim lineIndex As Long
    Dim failureNumber As Long
    Dim failureText As String

    On Error GoTo Failed
    If Len(Dir$(filePath, vbNormal Or vbReadOnly Or vbHidden Or vbSystem)) = 0 Then
        Err.Raise vbObjectError + 2115, "ADU_LoadEmployeeNames", "Выбранный текстовый файл не найден."
    End If
    fileText = ADU_ReadTextFile(filePath)
    fileText = Replace(fileText, vbCrLf, vbLf)
    fileText = Replace(fileText, vbCr, vbLf)
    lines = Split(fileText, vbLf)
    For lineIndex = LBound(lines) To UBound(lines)
        fullName = ADU_NormalizeSpaces(CStr(lines(lineIndex)))
        If Len(fullName) > 0 Then
            If Not ADU_IsThreePartName(fullName) Then
                Err.Raise vbObjectError + 2112, "ADU_LoadEmployeeNames", _
                          "В строке " & CStr(lineIndex + 1) & " должно быть ровно три слова: " & fullName
            End If
            names.Add ADU_CapitalizeFullName(fullName)
        End If
    Next lineIndex
    If names.Count = 0 Then
        Err.Raise vbObjectError + 2113, "ADU_LoadEmployeeNames", _
                  "Файл не содержит ни одной строки с ФИО. Таблица пользователей не изменена."
    End If
    Set ADU_LoadEmployeeNames = names
    Exit Function

Failed:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error GoTo 0
    Err.Raise failureNumber, "ADU_LoadEmployeeNames", failureText
End Function

Private Function ADU_ReadTextFile(ByVal filePath As String) As String
    Dim binaryStream As Object
    Dim textStream As Object
    Dim fileBytes As Variant
    Dim byteCount As Long
    Dim firstIndex As Long
    Dim lastIndex As Long
    Dim charsetName As String
    Dim fileText As String
    Dim failureNumber As Long
    Dim failureText As String

    On Error GoTo Failed
    Set binaryStream = CreateObject("ADODB.Stream")
    binaryStream.Type = 1
    binaryStream.Open
    binaryStream.LoadFromFile filePath
    byteCount = CLng(binaryStream.Size)
    If byteCount = 0 Then
        Err.Raise vbObjectError + 2114, "ADU_ReadTextFile", "Текстовый файл пуст."
    End If
    fileBytes = binaryStream.Read
    binaryStream.Close
    Set binaryStream = Nothing
    firstIndex = LBound(fileBytes)
    lastIndex = UBound(fileBytes)

    If byteCount >= 3 Then
        If CLng(fileBytes(firstIndex)) = 239 And _
           CLng(fileBytes(firstIndex + 1)) = 187 And _
           CLng(fileBytes(firstIndex + 2)) = 191 Then charsetName = "utf-8"
    End If
    If Len(charsetName) = 0 And byteCount >= 2 Then
        If CLng(fileBytes(firstIndex)) = 255 And CLng(fileBytes(firstIndex + 1)) = 254 Then
            charsetName = "unicode"
        ElseIf CLng(fileBytes(firstIndex)) = 254 And CLng(fileBytes(firstIndex + 1)) = 255 Then
            charsetName = "unicodeFFFE"
        End If
    End If
    If Len(charsetName) = 0 Then
        If ADU_IsValidUtf8(fileBytes, firstIndex, lastIndex) Then
            charsetName = "utf-8"
        Else
            charsetName = "windows-1251"
        End If
    End If
    Set textStream = CreateObject("ADODB.Stream")
    textStream.Type = 2
    textStream.Charset = charsetName
    textStream.Open
    textStream.LoadFromFile filePath
    fileText = textStream.ReadText(-1)
    textStream.Close
    Set textStream = Nothing
    If Len(fileText) > 0 Then
        If AscW(Left$(fileText, 1)) = -257 Then fileText = Mid$(fileText, 2)
    End If
    ADU_ReadTextFile = fileText
    Exit Function

Failed:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error Resume Next
    If Not binaryStream Is Nothing Then binaryStream.Close
    If Not textStream Is Nothing Then textStream.Close
    Set binaryStream = Nothing
    Set textStream = Nothing
    On Error GoTo 0
    Err.Raise failureNumber, "ADU_ReadTextFile", failureText
End Function

Private Function ADU_IsValidUtf8( _
    ByRef fileBytes As Variant, ByVal firstIndex As Long, ByVal lastIndex As Long) As Boolean
    Dim i As Long
    Dim firstByte As Long
    Dim secondByte As Long
    Dim thirdByte As Long
    Dim fourthByte As Long

    i = firstIndex
    Do While i <= lastIndex
        firstByte = CLng(fileBytes(i))
        If firstByte <= 127 Then
            i = i + 1
        ElseIf firstByte >= 194 And firstByte <= 223 Then
            If i + 1 > lastIndex Then Exit Function
            secondByte = CLng(fileBytes(i + 1))
            If secondByte < 128 Or secondByte > 191 Then Exit Function
            i = i + 2
        ElseIf firstByte >= 224 And firstByte <= 239 Then
            If i + 2 > lastIndex Then Exit Function
            secondByte = CLng(fileBytes(i + 1))
            thirdByte = CLng(fileBytes(i + 2))
            If secondByte < 128 Or secondByte > 191 Then Exit Function
            If thirdByte < 128 Or thirdByte > 191 Then Exit Function
            If firstByte = 224 And secondByte < 160 Then Exit Function
            If firstByte = 237 And secondByte > 159 Then Exit Function
            i = i + 3
        ElseIf firstByte >= 240 And firstByte <= 244 Then
            If i + 3 > lastIndex Then Exit Function
            secondByte = CLng(fileBytes(i + 1))
            thirdByte = CLng(fileBytes(i + 2))
            fourthByte = CLng(fileBytes(i + 3))
            If secondByte < 128 Or secondByte > 191 Then Exit Function
            If thirdByte < 128 Or thirdByte > 191 Then Exit Function
            If fourthByte < 128 Or fourthByte > 191 Then Exit Function
            If firstByte = 240 And secondByte < 144 Then Exit Function
            If firstByte = 244 And secondByte > 143 Then Exit Function
            i = i + 4
        Else
            Exit Function
        End If
    Loop
    ADU_IsValidUtf8 = True
End Function

Private Function ADU_CapitalizeFullName(ByVal value As String) As String
    Dim parts As Variant
    Dim i As Long

    parts = Split(ADU_NormalizeSpaces(value), " ")
    For i = LBound(parts) To UBound(parts)
        parts(i) = UCase$(Left$(CStr(parts(i)), 1)) & LCase$(Mid$(CStr(parts(i)), 2))
    Next i
    ADU_CapitalizeFullName = Join(parts, " ")
End Function

Private Function ADU_NormalizeSpaces(ByVal value As String) As String
    value = Replace(value, Chr$(13), " ")
    value = Replace(value, Chr$(7), " ")
    value = Replace(value, Chr$(11), " ")
    value = Replace(value, vbTab, " ")
    value = Replace(value, ChrW$(160), " ")
    value = Trim$(value)
    Do While InStr(1, value, "  ", vbBinaryCompare) > 0
        value = Replace(value, "  ", " ")
    Loop
    ADU_NormalizeSpaces = value
End Function

Private Function ADU_IsThreePartName(ByVal value As String) As Boolean
    Dim parts As Variant

    If Len(value) = 0 Then Exit Function
    parts = Split(value, " ")
    ADU_IsThreePartName = (UBound(parts) = 2)
End Function

Private Function ADU_EscapeLDAP(ByVal value As String) As String
    Dim i As Long
    Dim character As String
    Dim escaped As String

    For i = 1 To Len(value)
        character = Mid$(value, i, 1)
        Select Case character
            Case Chr$(0): escaped = escaped & "\00"
            Case "(": escaped = escaped & "\28"
            Case ")": escaped = escaped & "\29"
            Case "*": escaped = escaped & "\2a"
            Case "\": escaped = escaped & "\5c"
            Case Else: escaped = escaped & character
        End Select
    Next i

    ADU_EscapeLDAP = escaped
End Function

Private Function ADU_FieldText(ByVal recordset As Object, ByVal fieldName As String) As String
    Dim value As Variant

    value = recordset.Fields(fieldName).Value
    If IsNull(value) Or IsEmpty(value) Then
        ADU_FieldText = ""
    Else
        ADU_FieldText = Trim$(CStr(value))
    End If
End Function

Private Function ADU_CellText(ByVal tbl As Table, ByVal rowIndex As Long, ByVal columnIndex As Long) As String
    Dim value As String

    value = tbl.Cell(rowIndex, columnIndex).Range.Text
    Do While Len(value) > 0 And (Right$(value, 1) = Chr$(13) Or Right$(value, 1) = Chr$(7))
        value = Left$(value, Len(value) - 1)
    Loop
    ADU_CellText = Trim$(value)
End Function

Private Sub ADU_SetCellText(ByVal tbl As Table, ByVal rowIndex As Long, ByVal columnIndex As Long, ByVal value As String)
    tbl.Cell(rowIndex, columnIndex).Range.Text = value
End Sub

Private Function ADU_HasOutputData(ByVal tbl As Table, ByVal rowIndex As Long, ByVal columnCount As Long) As Boolean
    Dim columnIndex As Long

    For columnIndex = 3 To columnCount
        If Len(ADU_NormalizeSpaces(ADU_CellText(tbl, rowIndex, columnIndex))) > 0 Then
            ADU_HasOutputData = True
            Exit Function
        End If
    Next columnIndex
End Function

Private Function ADU_ChooseUser(ByVal users As Collection, ByRef selectedUser As Variant, ByRef abortRun As Boolean) As Boolean
    Dim i As Long
    Dim answer As VbMsgBoxResult
    Dim userInfo As Variant
    Dim prompt As String

    For i = 1 To users.Count
        userInfo = users(i)
        prompt = "Найдено несколько учетных записей (" & CStr(i) & " из " & CStr(users.Count) & ")." & vbCrLf & vbCrLf & _
                 ADU_UserSummary(userInfo) & vbCrLf & vbCrLf & _
                 "Да — выбрать эту учетную запись; Нет — показать следующую; Отмена — остановить макрос."
        answer = MsgBox(prompt, vbQuestion + vbYesNoCancel + vbDefaultButton2, "Выбор учетной записи AD")
        If answer = vbYes Then
            selectedUser = userInfo
            ADU_ChooseUser = True
            Exit Function
        ElseIf answer = vbCancel Then
            abortRun = True
            Exit Function
        End If
    Next i
End Function

Private Function ADU_UserSummary(ByVal userInfo As Variant) As String
    ADU_UserSummary = _
        "ФИО: " & CStr(userInfo(0)) & vbCrLf & _
        "Должность: " & CStr(userInfo(1)) & vbCrLf & _
        "Подразделение: " & CStr(userInfo(2)) & vbCrLf & _
        "Организация: " & CStr(userInfo(3)) & vbCrLf & _
        "Email: " & CStr(userInfo(4)) & vbCrLf & _
        "Кабинет: " & CStr(userInfo(5)) & vbCrLf & _
        "Телефон: " & CStr(userInfo(6)) & vbCrLf & _
        "Учетная запись: " & CStr(userInfo(7)) & vbCrLf & _
        "UPN: " & CStr(userInfo(8))
End Function

Private Function ADU_ContactText(ByVal userInfo As Variant) As String
    Dim value As String

    If Len(CStr(userInfo(4))) > 0 Then value = CStr(userInfo(4))
    If Len(CStr(userInfo(5))) > 0 Then value = ADU_AppendPart(value, CStr(userInfo(5)))
    If Len(CStr(userInfo(6))) > 0 Then value = ADU_AppendPart(value, CStr(userInfo(6)))
    ADU_ContactText = value
End Function

Private Function ADU_AccountText(ByVal userInfo As Variant) As String
    Dim account As String
    Dim upn As String
    Dim domain As String

    account = Trim$(CStr(userInfo(7)))
    upn = Trim$(CStr(userInfo(8)))
    domain = ""
    If InStrRev(upn, "@") > 0 Then domain = Trim$(Mid$(upn, InStrRev(upn, "@") + 1))
    If Len(domain) = 0 Then domain = ADU_DEFAULT_DOMAIN
    If Len(account) > 0 Then
        If InStr(1, account, "@", vbBinaryCompare) > 0 Then
            ADU_AccountText = account
        Else
            ADU_AccountText = account & "@" & domain
        End If
    ElseIf InStr(1, upn, "@", vbBinaryCompare) > 0 Then
        ADU_AccountText = upn
    End If
End Function

Private Function ADU_AppendPart(ByVal currentValue As String, ByVal part As String) As String
    If Len(currentValue) = 0 Then
        ADU_AppendPart = part
    Else
        ADU_AppendPart = currentValue & ", " & part
    End If
End Function

Private Function ADU_ApplyConfirmerText( _
    ByVal doc As Document, ByVal roleTable As Table, ByVal confirmerText As String) As String
    Dim searchRange As Range
    Dim paragraph As Paragraph
    Dim paragraphRange As Range
    Dim scanRange As Range
    Dim replaceRange As Range
    Dim insertedRange As Range
    Dim paragraphText As String
    Dim scanText As String
    Dim replacementText As String
    Dim normalizedConfirmer As String
    Dim confirmerLabel As String
    Dim leadingLength As Long
    Dim contentStart As Long
    Dim contentEnd As Long
    Dim separatorSearchStart As Long
    Dim separatorPosition As Long
    Dim insertStart As Long
    Dim insertEnd As Long
    Dim labelEnd As Long
    Dim suffixCharacter As String

    normalizedConfirmer = Trim$(confirmerText)
    If Len(normalizedConfirmer) = 0 Then Exit Function
    If roleTable Is Nothing Then
        ADU_ApplyConfirmerText = "Таблица ролей не найдена; подтверждающий доступ не заполнен."
        Exit Function
    End If
    normalizedConfirmer = Replace(normalizedConfirmer, "\n", Chr$(11))
    normalizedConfirmer = Replace(normalizedConfirmer, vbCrLf, Chr$(11))
    normalizedConfirmer = Replace(normalizedConfirmer, vbLf, Chr$(11))
    normalizedConfirmer = Replace(normalizedConfirmer, vbCr, Chr$(11))
    Do While Len(normalizedConfirmer) > 0 And _
             (Left$(normalizedConfirmer, 1) = vbCr Or Left$(normalizedConfirmer, 1) = Chr$(11))
        normalizedConfirmer = Mid$(normalizedConfirmer, 2)
    Loop
    Do While Len(normalizedConfirmer) > 0 And _
             (Right$(normalizedConfirmer, 1) = vbCr Or Right$(normalizedConfirmer, 1) = Chr$(11))
        normalizedConfirmer = Left$(normalizedConfirmer, Len(normalizedConfirmer) - 1)
    Loop
    If Len(normalizedConfirmer) = 0 Then Exit Function
    confirmerLabel = "Подтверждающий доступ"
    Set searchRange = doc.Range(roleTable.Range.End, doc.Content.End)

    For Each paragraph In searchRange.Paragraphs
        Set paragraphRange = paragraph.Range
        paragraphText = paragraphRange.Text
        leadingLength = Len(paragraphText) - Len(LTrim$(paragraphText))
        labelEnd = leadingLength + Len(confirmerLabel)
        If StrComp(Mid$(paragraphText, leadingLength + 1, Len(confirmerLabel)), _
                   confirmerLabel, vbTextCompare) = 0 Then
            suffixCharacter = Mid$(paragraphText, labelEnd + 1, 1)
            If Len(suffixCharacter) = 0 Or suffixCharacter = ":" Or _
               suffixCharacter = " " Or suffixCharacter = vbTab Or _
               suffixCharacter = "_" Or suffixCharacter = "-" Or _
               suffixCharacter = Chr$(13) Or suffixCharacter = Chr$(7) Or _
               suffixCharacter = Chr$(11) Then
                contentStart = labelEnd + 1
                If suffixCharacter = ":" Then contentStart = contentStart + 1
                separatorSearchStart = contentStart
                Do While separatorSearchStart <= Len(paragraphText)
                    suffixCharacter = Mid$(paragraphText, separatorSearchStart, 1)
                    If suffixCharacter = " " Or suffixCharacter = vbTab Then
                        separatorSearchStart = separatorSearchStart + 1
                    Else
                        Exit Do
                    End If
                Loop

                insertStart = paragraphRange.Start + separatorSearchStart - 1
                Set scanRange = doc.Range(insertStart, doc.Content.End)
                scanText = scanRange.Text
                separatorPosition = ADU_FindConfirmerSeparator(scanText, 1)
                If separatorPosition > 0 Then
                    insertEnd = insertStart + separatorPosition - 1
                Else
                    contentEnd = Len(paragraphText)
                    Do While contentEnd > 0
                        suffixCharacter = Mid$(paragraphText, contentEnd, 1)
                        If suffixCharacter = Chr$(13) Or suffixCharacter = Chr$(7) Then
                            contentEnd = contentEnd - 1
                        Else
                            Exit Do
                        End If
                    Loop
                End If

                If separatorPosition = 0 Then insertEnd = paragraphRange.Start + contentEnd
                If insertEnd < insertStart Then insertEnd = insertStart
                Set replaceRange = doc.Range(insertStart, insertEnd)
                If separatorPosition > 0 Then
                    replacementText = Chr$(11) & normalizedConfirmer & Chr$(11)
                Else
                    replacementText = Chr$(11) & normalizedConfirmer
                End If
                replaceRange.Text = replacementText
                Set insertedRange = doc.Range(insertStart, insertStart + Len(replacementText))
                insertedRange.Font.Size = 10
                ADU_ApplyConfirmerText = "Подтверждающий доступ заполнен."
                Exit Function
            End If
        End If
    Next paragraph

    ADU_ApplyConfirmerText = "После таблицы ролей не найдена строка, начинающаяся с «Подтверждающий доступ»; текст не вставлен."
End Function

Private Function ADU_FindConfirmerSeparator( _
    ByVal value As String, ByVal startIndex As Long) As Long
    Dim i As Long
    Dim runCharacter As String
    Dim runLength As Long

    i = startIndex
    Do While i <= Len(value)
        runCharacter = Mid$(value, i, 1)
        If runCharacter = "_" Or runCharacter = "-" Then
            runLength = 1
            Do While i + runLength <= Len(value)
                If Mid$(value, i + runLength, 1) <> runCharacter Then Exit Do
                runLength = runLength + 1
            Loop
            If runLength >= 3 Then
                ADU_FindConfirmerSeparator = i
                Exit Function
            End If
            i = i + runLength
        Else
            i = i + 1
        End If
    Loop
End Function

Private Function ADU_FindRoleTable(ByVal doc As Document, ByVal columnCount As Long, ByVal tableLimit As Long, ByRef foundTable As Table, ByRef foundHeaderRow As Long) As Boolean
    Dim tableIndex As Long
    Dim tableToCheck As Table

    If tableLimit > doc.Tables.Count Then tableLimit = doc.Tables.Count
    For tableIndex = 1 To tableLimit
        Set tableToCheck = doc.Tables(tableIndex)
        foundHeaderRow = ADU_FindNumberHeader(tableToCheck, columnCount)
        If foundHeaderRow > 0 Then
            Set foundTable = tableToCheck
            ADU_FindRoleTable = True
            Exit Function
        End If
    Next tableIndex
End Function

Private Function ADU_ApplyRoleTemplate( _
    ByVal targetTable As Table, ByVal targetHeaderRow As Long, _
    ByVal columnCount As Long, ByVal selectedTemplate As Object, _
    ByVal appendRoles As Boolean) As String
    Dim roleRows As Collection
    Dim failureNumber As Long
    Dim failureText As String

    On Error GoTo Failed
    Set roleRows = selectedTemplate.Item("RoleRows")
    ADU_ApplyRoleRows targetTable, targetHeaderRow, columnCount, roleRows, appendRoles
    If appendRoles Then
        ADU_ApplyRoleTemplate = "Роли добавлены к существующим: " & CStr(selectedTemplate.Item("DisplayName"))
    Else
        ADU_ApplyRoleTemplate = "Шаблон применен: " & CStr(selectedTemplate.Item("DisplayName"))
    End If
    Exit Function

Failed:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error GoTo 0
    Err.Raise failureNumber, "ADU_ApplyRoleTemplate", failureText
End Function

Private Function ADU_FormControl(ByVal form As Object, ByVal frameName As String, ByVal controlName As String) As Object
    If Len(frameName) = 0 Then
        Set ADU_FormControl = form.Controls(controlName)
    Else
        Set ADU_FormControl = form.Controls(frameName).Controls(controlName)
    End If
End Function

Public Sub ADU_OpenMRIP(ByVal filePath As String)
    Dim fso As Object
    Dim shellApp As Object
    Dim targetPath As String

    On Error GoTo Failed
    filePath = Trim$(filePath)
    If Len(filePath) = 0 Then
        MsgBox "Путь к МРИП не найден для выбранного набора ролей.", _
               vbInformation, "Открыть МРИП"
        Exit Sub
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists(filePath) Then
        targetPath = filePath
    Else
        targetPath = fso.GetParentFolderName(filePath)
        If Len(targetPath) = 0 Or Not fso.FolderExists(targetPath) Then
            MsgBox "Путь к МРИП не найден: " & targetPath, _
                   vbInformation, "Открыть МРИП"
            Exit Sub
        End If
    End If

    Set shellApp = CreateObject("Shell.Application")
    shellApp.ShellExecute targetPath, "", "", "open", 1
    Set shellApp = Nothing
    Set fso = Nothing
    Exit Sub

Failed:
    MsgBox "Не удалось открыть МРИП или папку с ним: " & Err.Description, _
           vbExclamation, "Открыть МРИП"
End Sub

Public Function ADU_RefreshPickerCaches( _
    ByRef templateData As String, ByRef reasonData As String, _
    ByRef helpText As String) As Boolean
    Dim templates As Collection
    Dim templateNames As Collection
    Dim reasonOptions As Object
    Dim departmentMap As Object
    Dim abbreviationMap As Object
    Dim columnCount As Long

    On Error GoTo Failed
    If gAduPickerRequestType = 0 Or Len(gAduPickerSettingsFolder) = 0 Then
        MsgBox "Не удалось определить контекст формы для обновления кэша.", _
               vbExclamation, "Обновить кэш"
        Exit Function
    End If

    columnCount = ADU_TemplateRoleColumnCount(gAduPickerRequestType)
    ADU_ClearCacheFiles gAduPickerSettingsFolder

    Set reasonOptions = ADU_LoadReasonOptions( _
        gAduPickerSettingsFolder, gAduPickerTemplateFolder, gAduPickerRequestType)
    Set templates = ADU_ListExcelTemplates( _
        gAduPickerTemplateFolder, columnCount, gAduPickerSettingsFolder, templateNames)
    Set departmentMap = ADU_LoadReferenceMap( _
        gAduPickerSettingsFolder, gAduPickerTemplateFolder, gAduPickerRequestType, _
        ADU_DEPARTMENT_SHEET_PREFIX, "departments")
    Set abbreviationMap = ADU_LoadReferenceMap( _
        gAduPickerSettingsFolder, gAduPickerTemplateFolder, gAduPickerRequestType, _
        ADU_ABBREVIATION_SHEET_PREFIX, "abbreviations")

    Set gAduPickerTemplates = templates
    Set gAduPickerTemplateNames = templateNames
    Set gAduPickerReasonOptions = reasonOptions
    templateData = ADU_BuildTemplateData(templates, templateNames)
    reasonData = ADU_BuildReasonData(reasonOptions)
    helpText = ADU_BuildPickerHelpText( _
        templateNames.Count, gAduPickerRoleTargetFound, gAduPickerEmployeeTargetFound)
    ADU_RefreshPickerCaches = True
    Exit Function

Failed:
    MsgBox "Не удалось обновить кэш: " & Err.Description, vbExclamation, "Обновить кэш"
    Err.Clear
End Function

Private Sub ADU_ClearCacheFiles(ByVal settingsFolder As String)
    Dim fso As Object
    Dim cacheNames As Variant
    Dim cachePath As String
    Dim i As Long

    Set fso = CreateObject("Scripting.FileSystemObject")
    cacheNames = Array( _
        ADU_ROLE_CACHE_ACCESS, ADU_ROLE_CACHE_TERMINATION, _
        ADU_REASON_CACHE_ACCESS, ADU_REASON_CACHE_TERMINATION, _
        "departments_access.cache", "departments_termination.cache", _
        "abbreviations_access.cache", "abbreviations_termination.cache")
    For i = LBound(cacheNames) To UBound(cacheNames)
        cachePath = settingsFolder & "\" & CStr(cacheNames(i))
        If fso.FileExists(cachePath) Then fso.DeleteFile cachePath, True
    Next i
End Sub

Private Function ADU_TemplateRoleColumnCount(ByVal requestType As Long) As Long
    If requestType = ADU_REQUEST_TERMINATION Then
        ADU_TemplateRoleColumnCount = 2
    Else
        ADU_TemplateRoleColumnCount = 5
    End If
End Function

Private Function ADU_BuildReasonData(ByVal reasonOptions As Object) As String
    Dim keys As Variant
    Dim result As String
    Dim i As Long

    If reasonOptions Is Nothing Then Exit Function
    If reasonOptions.Count = 0 Then Exit Function
    keys = reasonOptions.Keys
    For i = LBound(keys) To UBound(keys)
        If Len(result) > 0 Then result = result & vbCrLf
        result = result & CStr(keys(i))
    Next i
    ADU_BuildReasonData = result
End Function

Private Function ADU_BuildPickerHelpText( _
    ByVal templateCount As Long, ByVal roleTargetFound As Boolean, _
    ByVal employeeTargetFound As Boolean) As String
    If Not roleTargetFound And Not employeeTargetFound Then
        ADU_BuildPickerHelpText = "Формат заявки не удовлетворяет предварительным условиям: не найдены таблица ролей и маркер сотрудников. Каталог ниже доступен для просмотра; запуск обработки отменит изменения."
    ElseIf Not roleTargetFound Then
        ADU_BuildPickerHelpText = "Формат заявки не удовлетворяет предварительным условиям заполнения ролей: таблица ролей не найдена. Каталог ниже доступен для просмотра, применять шаблоны нельзя; пользователей из AD можно обработать отдельно."
    ElseIf Not employeeTargetFound Then
        ADU_BuildPickerHelpText = "Не найден маркер сотрудников. Каталог ролей доступен для просмотра, запуск обработки не изменит документ."
    ElseIf templateCount = 0 Then
        ADU_BuildPickerHelpText = "Подходящие XLSX-шаблоны в папке не найдены. Пользователей из AD можно обработать отдельно."
    Else
        ADU_BuildPickerHelpText = "При необходимости задайте фильтры и нажмите «Фильтр». Первый пункт оставляет роли без изменений."
    End If
End Function

Public Sub ADU_ShowTemplatePreview(ByVal templateIndex As Long)
    Dim previewText As String
    Dim previewForm As Object
    Dim previewBox As Object
    Dim templateItem As Object
    Dim failureNumber As Long
    Dim failureText As String

    On Error GoTo Failed
    If gAduPickerTemplates Is Nothing Then
        MsgBox "Список шаблонов ещё не загружен.", vbInformation, "Просмотр шаблона"
        Exit Sub
    End If
    If templateIndex < 1 Or templateIndex > gAduPickerTemplates.Count Then
        MsgBox "Выбранный шаблон не найден в списке.", vbInformation, "Просмотр шаблона"
        Exit Sub
    End If
    previewText = ADU_BuildTemplatePreview(templateIndex)
    Set templateItem = gAduPickerTemplates(templateIndex)

    Set previewForm = VBA.UserForms.Add("frmADUTemplatePreview")
    Set previewBox = previewForm.Controls("txtPreview")
    previewBox.Text = previewText
    previewForm.Caption = "Просмотр шаблона — " & _
        CStr(templateItem.Item("TemplateName")) & " — v" & ADU_VERSION
    previewForm.Show vbModal
    Unload previewForm
    Set previewBox = Nothing
    Set previewForm = Nothing
    Set templateItem = Nothing
    Exit Sub

Failed:
    failureNumber = Err.Number
    failureText = Err.Description
    If failureNumber = 438 Or failureNumber = 424 Or failureNumber = 91 Then
        failureText = "Форма frmADUTemplatePreview не найдена или не соответствует коду. " & _
                      "Добавьте UserForm с именем frmADUTemplatePreview и вставьте в неё код " & _
                      "из frmADUTemplatePreview_code.txt."
    End If
    On Error Resume Next
    If Not previewForm Is Nothing Then Unload previewForm
    Set previewBox = Nothing
    Set previewForm = Nothing
    Set templateItem = Nothing
    On Error GoTo 0
    MsgBox "Не удалось показать состав шаблона: " & failureText, _
           vbExclamation, "Просмотр шаблона"
End Sub

Private Function ADU_BuildTemplatePreview(ByVal templateIndex As Long) As String
    Dim templateItem As Object
    Dim roleRows As Collection
    Dim roleHeaders As Variant
    Dim roleValues As Variant
    Dim lines As New Collection
    Dim headersText As String
    Dim fieldLabel As String
    Dim fieldValue As String
    Dim rowIndex As Long
    Dim columnIndex As Long

    If gAduPickerTemplates Is Nothing Then Exit Function
    If templateIndex < 1 Or templateIndex > gAduPickerTemplates.Count Then Exit Function
    Set templateItem = gAduPickerTemplates(templateIndex)
    Set roleRows = templateItem.Item("RoleRows")
    roleHeaders = templateItem.Item("RoleHeaders")

    lines.Add "Поля шаблона:"
    lines.Add "  Отображаемое имя: " & ADU_PreviewField(CStr(templateItem.Item("DisplayName")))
    lines.Add "  Имя_Шаблона: " & ADU_PreviewField(CStr(templateItem.Item("TemplateName")))
    lines.Add "  ОСТ: " & ADU_PreviewField(CStr(templateItem.Item("OST")))
    lines.Add "  Отдел: " & ADU_PreviewField(CStr(templateItem.Item("Department")))
    lines.Add "  Книга: " & ADU_PreviewField(CStr(templateItem.Item("WorkbookPath")))
    lines.Add "  Лист: " & ADU_PreviewField(CStr(templateItem.Item("WorksheetName")))
    fieldValue = ADU_PreviewField(CStr(templateItem.Item("Comment")))
    If Len(fieldValue) = 0 Then fieldValue = "(не задан)"
    lines.Add "  Комментарий: " & fieldValue
    fieldValue = ADU_PreviewField(CStr(templateItem.Item("MRIPPath")))
    If Len(fieldValue) = 0 Then fieldValue = "(не задан)"
    lines.Add "  Путь к МРИП: " & fieldValue
    lines.Add ""

    For columnIndex = 0 To UBound(roleHeaders)
        fieldLabel = Trim$(CStr(roleHeaders(columnIndex)))
        If Len(fieldLabel) = 0 Then fieldLabel = "Поле " & CStr(columnIndex + 1)
        If Len(headersText) > 0 Then headersText = headersText & " | "
        headersText = headersText & fieldLabel
    Next columnIndex
    lines.Add "Описание ролей (поля): " & headersText
    lines.Add "Состав шаблона (строк ролей: " & CStr(roleRows.Count) & "):"
    For rowIndex = 1 To roleRows.Count
        roleValues = roleRows(rowIndex)
        lines.Add "Строка " & CStr(rowIndex) & ":"
        For columnIndex = 0 To UBound(roleValues)
            fieldLabel = Trim$(CStr(roleHeaders(columnIndex)))
            If Len(fieldLabel) = 0 Then fieldLabel = "Поле " & CStr(columnIndex + 1)
            fieldValue = ADU_PreviewField(CStr(roleValues(columnIndex)))
            If Len(fieldValue) = 0 Then fieldValue = "(пусто)"
            lines.Add "  " & fieldLabel & ": " & fieldValue
        Next columnIndex
    Next rowIndex
    ADU_BuildTemplatePreview = ADU_JoinCollection(lines, vbCrLf)
End Function

Private Function ADU_PreviewField(ByVal value As String) As String
    value = Replace(value, vbCrLf, " ")
    value = Replace(value, vbCr, " ")
    value = Replace(value, vbLf, " ")
    value = Replace(value, vbTab, " ")
    ADU_PreviewField = Trim$(value)
End Function

Private Function ADU_ReadRoleHeaders(ByVal worksheet As Object, ByVal columnCount As Long) As Variant
    Dim headers() As String
    Dim columnIndex As Long

    ReDim headers(0 To columnCount - 1)
    For columnIndex = 1 To columnCount
        headers(columnIndex - 1) = ADU_ExcelCellText(worksheet, 2, columnIndex + 3)
    Next columnIndex
    ADU_ReadRoleHeaders = headers
End Function

Private Function ADU_BuildTemplateData(ByVal templates As Collection, ByVal templateNames As Collection) As String
    Dim i As Long
    Dim templateItem As Object
    Dim line As String

    For i = 1 To templates.Count
        Set templateItem = templates(i)
        line = ADU_FieldSafe(CStr(templateNames(i))) & vbTab & _
               ADU_FieldSafe(CStr(templateItem.Item("TemplateName"))) & vbTab & _
               ADU_FieldSafe(CStr(templateItem.Item("OST"))) & vbTab & _
               ADU_FieldSafe(CStr(templateItem.Item("Department"))) & vbTab & _
               ADU_FieldSafe(CStr(templateItem.Item("Comment"))) & vbTab & _
               ADU_FieldSafe(CStr(templateItem.Item("MRIPPath")))
        If i > 1 Then ADU_BuildTemplateData = ADU_BuildTemplateData & vbCrLf
        ADU_BuildTemplateData = ADU_BuildTemplateData & line
    Next i
End Function

Private Function ADU_FieldSafe(ByVal value As String) As String
    value = Replace(value, vbTab, " ")
    value = Replace(value, vbCr, " ")
    value = Replace(value, vbLf, " ")
    ADU_FieldSafe = value
End Function

Private Sub ADU_FillReasonCombo(ByVal reasonBox As Object, ByVal reasonOptions As Object)
    Dim keys As Variant
    Dim i As Long

    reasonBox.Clear
    If reasonOptions.Count = 0 Then Exit Sub
    keys = reasonOptions.Keys
    For i = LBound(keys) To UBound(keys)
        reasonBox.AddItem CStr(keys(i))
    Next i
    reasonBox.ListIndex = 0
End Sub

Private Function ADU_ShowRunOptions( _
    ByVal settingsFolder As String, ByVal templateFolder As String, _
    ByRef templateNames As Collection, ByRef templates As Collection, _
    ByRef reasonOptions As Object, _
    ByVal requestType As Long, ByVal roleTargetFound As Boolean, _
    ByVal employeeTargetFound As Boolean, ByRef fillFromAD As Boolean, ByRef replaceExisting As Boolean, _
    ByRef appendRoles As Boolean, ByRef generateContents As Boolean, _
    ByRef filterDisabled As Boolean, ByRef employeeFilePath As String, _
    ByRef selectedTemplateIndex As Long, ByRef basisText As String, _
    ByRef confirmerText As String) As Boolean
    Dim picker As Object
    Dim reasonBox As Object
    Dim filterBox As Object
    Dim dataBox As Object
    Dim helpLabel As Object
    Dim restoreBox As Object
    Dim employeeFileBox As Object
    Dim confirmerBox As Object
    Dim stateParts As Variant
    Dim helpText As String
    Dim requestLabel As String
    Dim restoreText As String
    Dim selectedTemplateName As String
    Dim failureNumber As Long
    Dim failureText As String

    On Error GoTo Failed
    gAduPickerSettingsFolder = settingsFolder
    gAduPickerTemplateFolder = templateFolder
    gAduPickerRequestType = requestType
    gAduPickerRoleTargetFound = roleTargetFound
    gAduPickerEmployeeTargetFound = employeeTargetFound
    Set gAduPickerTemplates = templates
    Set gAduPickerTemplateNames = templateNames
    Set gAduPickerReasonOptions = reasonOptions
    If requestType = ADU_REQUEST_ACCESS Then
        requestLabel = "предоставление доступа"
    Else
        requestLabel = "прекращение доступа"
    End If

    Set picker = VBA.UserForms.Add("frmADUTemplatePicker")
    picker.Caption = "Параметры обработки — " & requestLabel & " — v" & ADU_VERSION
    Set dataBox = ADU_FormControl(picker, "fraRoles", "txtTemplateData")
    dataBox.Text = ADU_BuildTemplateData(templates, templateNames)
    Set helpLabel = ADU_FormControl(picker, "fraRoles", "lblRoleHelp")
    Set reasonBox = ADU_FormControl(picker, "fraReason", "cmbReason")
    Set filterBox = ADU_FormControl(picker, "fraAD", "chkFilterDisabled")
    Set employeeFileBox = ADU_FormControl(picker, "fraAD", "txtEmployeeFile")
    Set confirmerBox = ADU_FormControl(picker, "", "txtConfirmerAccess")
    confirmerBox.Value = ADU_LoadConfirmer(settingsFolder)
    ADU_FillReasonCombo reasonBox, reasonOptions
    Set restoreBox = ADU_FormControl(picker, "fraRoles", "txtRestoreState")
    If ADU_LoadRunState(settingsFolder, requestType, restoreText) Then
        restoreBox.Text = restoreText
    End If
    helpText = ADU_BuildPickerHelpText(templateNames.Count, roleTargetFound, employeeTargetFound)
    helpLabel.Caption = helpText

    picker.Show vbModal

    Set templates = gAduPickerTemplates
    Set templateNames = gAduPickerTemplateNames
    Set reasonOptions = gAduPickerReasonOptions
    confirmerText = CStr(confirmerBox.Value)
    ADU_SaveConfirmer settingsFolder, confirmerText
    stateParts = Split(CStr(picker.Tag), "|")
    If UBound(stateParts) >= 1 Then
        If CStr(stateParts(0)) = "1" Then
            ADU_ShowRunOptions = True
            fillFromAD = CBool(ADU_FormControl(picker, "fraAD", "chkFillAD").Value)
            replaceExisting = CBool(ADU_FormControl(picker, "fraAD", "chkReplace").Value) And fillFromAD
            appendRoles = CBool(ADU_FormControl(picker, "fraRoles", "chkAppendRoles").Value)
            generateContents = CBool(ADU_FormControl(picker, "fraRoles", "chkGenerateContents").Value)
            filterDisabled = CBool(filterBox.Value)
            employeeFilePath = Trim$(CStr(employeeFileBox.Value))
            selectedTemplateIndex = CLng(stateParts(1))
            If IsNull(reasonBox.Value) Then
                basisText = ""
            Else
                basisText = Trim$(CStr(reasonBox.Value))
            End If
            If selectedTemplateIndex >= 1 And selectedTemplateIndex <= templateNames.Count Then
                selectedTemplateName = CStr(templateNames(selectedTemplateIndex))
            End If
            ADU_SaveRunState settingsFolder, requestType, fillFromAD, replaceExisting, _
                             appendRoles, generateContents, filterDisabled, _
                             selectedTemplateName, basisText, employeeFilePath
        End If
    End If
    Unload picker
    Set picker = Nothing
    Set reasonBox = Nothing
    Set filterBox = Nothing
    Set employeeFileBox = Nothing
    Set confirmerBox = Nothing
    Set dataBox = Nothing
    Set helpLabel = Nothing
    Set restoreBox = Nothing
    Exit Function

Failed:
    failureNumber = Err.Number
    failureText = Err.Description
    If failureNumber = 438 Or failureNumber = 424 Or failureNumber = 91 Then
        failureText = "Форма frmADUTemplatePicker не соответствует обновлённому коду. " & _
                      "Замените код формы содержимым frmADUTemplatePicker_code.txt и повторите запуск."
    End If
    On Error Resume Next
    If Not picker Is Nothing Then Unload picker
    Set picker = Nothing
    Set reasonBox = Nothing
    Set filterBox = Nothing
    Set employeeFileBox = Nothing
    Set confirmerBox = Nothing
    Set dataBox = Nothing
    Set helpLabel = Nothing
    Set restoreBox = Nothing
    On Error GoTo 0
    Err.Raise failureNumber, "ADU_ShowRunOptions", failureText
End Function

Private Function ADU_ListExcelTemplates( _
    ByVal templateFolder As String, ByVal columnCount As Long, _
    ByVal settingsFolder As String, ByRef templateNames As Collection) As Collection
    Dim templates As New Collection
    Dim filePaths As New Collection
    Dim excelApp As Object
    Dim workbook As Object
    Dim worksheet As Object
    Dim lastCell As Object
    Dim templateItem As Object
    Dim roleRows As Collection
    Dim fileName As String
    Dim filePath As String
    Dim templateName As String
    Dim ostName As String
    Dim departmentName As String
    Dim displayName As String
    Dim commentText As String
    Dim mripPath As String
    Dim roleValues As Variant
    Dim roleHeaders As Variant
    Dim fileIndex As Long
    Dim worksheetIndex As Long
    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim lastRow As Long
    Dim currentTemplateIndex As Long
    Dim failureNumber As Long
    Dim failureText As String
    Dim cacheFilePath As String

    Set templateNames = New Collection
    Set filePaths = ADU_ListXlsxFiles(templateFolder)

    If columnCount = 5 Then
        cacheFilePath = settingsFolder & "\" & ADU_ROLE_CACHE_ACCESS
    Else
        cacheFilePath = settingsFolder & "\" & ADU_ROLE_CACHE_TERMINATION
    End If
    If ADU_LoadRoleCache(cacheFilePath, filePaths, columnCount, templates, templateNames) Then
        Set ADU_ListExcelTemplates = templates
        Exit Function
    End If
    If filePaths.Count = 0 Then
        ADU_SaveRoleCache cacheFilePath, filePaths, templates, columnCount
        Set ADU_ListExcelTemplates = templates
        Exit Function
    End If

    On Error GoTo Failed
    Set excelApp = CreateObject("Excel.Application")
    excelApp.Visible = False
    excelApp.DisplayAlerts = False
    excelApp.AskToUpdateLinks = False
    excelApp.EnableEvents = False
    excelApp.ScreenUpdating = False
    excelApp.AutomationSecurity = 3

    For fileIndex = 1 To filePaths.Count
        filePath = CStr(filePaths(fileIndex))
        fileName = Mid$(filePath, InStrRev(filePath, "\") + 1)
        Set workbook = excelApp.Workbooks.Open(filePath, 0, True, , , , True, , , False, False, , False)

        For worksheetIndex = 1 To workbook.Worksheets.Count
            Set worksheet = workbook.Worksheets(worksheetIndex)
            If StrComp(Left$(CStr(worksheet.Name), 7), "Доступ.", vbTextCompare) = 0 Then
                If ADU_ExcelTemplateHeadersMatch(worksheet, columnCount + 4) Then
                    mripPath = ADU_ExcelCellText(worksheet, 1, 6)
                    Set lastCell = worksheet.Cells.Find("*", worksheet.Cells(1, 1), -4163, 2, 1, 2, False)
                    If lastCell Is Nothing Then
                        lastRow = 2
                    Else
                        lastRow = CLng(lastCell.Row)
                    End If

                    For rowIndex = 3 To lastRow
                        templateName = ADU_ExcelCellText(worksheet, rowIndex, 1)
                        ostName = ADU_ExcelCellText(worksheet, rowIndex, 2)
                        departmentName = ADU_ExcelCellText(worksheet, rowIndex, 3)
                        commentText = ADU_ExcelCellText(worksheet, rowIndex, columnCount + 4)

                        If Len(templateName) = 0 And Len(ostName) = 0 And Len(departmentName) = 0 Then
                            GoTo ContinueTemplateRow
                        End If

                        currentTemplateIndex = ADU_FindExcelTemplateIndex( _
                            templates, filePath, CStr(worksheet.Name), templateName, _
                            ostName, departmentName)
                        If currentTemplateIndex = 0 Then
                            Set templateItem = CreateObject("Scripting.Dictionary")
                            Set roleRows = New Collection
                            roleHeaders = ADU_ReadRoleHeaders(worksheet, columnCount)
                            displayName = ADU_TemplateDisplayName( _
                                templateName, ostName, departmentName, _
                                fileName, CStr(worksheet.Name))
                            templateItem.Add "WorkbookPath", filePath
                            templateItem.Add "WorksheetName", CStr(worksheet.Name)
                            templateItem.Add "TemplateName", templateName
                            templateItem.Add "OST", ostName
                            templateItem.Add "Department", departmentName
                            templateItem.Add "DisplayName", displayName
                            templateItem.Add "Comment", commentText
                            templateItem.Add "MRIPPath", mripPath
                            templateItem.Add "RoleHeaders", roleHeaders
                            templateItem.Add "RoleRows", roleRows
                            templates.Add templateItem
                            templateNames.Add displayName
                            currentTemplateIndex = templates.Count
                        End If

                        ReDim roleValues(0 To columnCount - 1)
                        For columnIndex = 1 To columnCount
                            roleValues(columnIndex - 1) = ADU_ExcelRoleCellText(worksheet, rowIndex, columnIndex + 3)
                        Next columnIndex
                        Set templateItem = templates(currentTemplateIndex)
                        If Len(commentText) > 0 And Len(CStr(templateItem.Item("Comment"))) = 0 Then
                            templateItem.Item("Comment") = commentText
                        End If
                        Set roleRows = templateItem.Item("RoleRows")
                        roleRows.Add roleValues
ContinueTemplateRow:
                    Next rowIndex
                End If
            End If
        Next worksheetIndex

        Set lastCell = Nothing
        Set worksheet = Nothing
        workbook.Close False
        Set workbook = Nothing
    Next fileIndex

    excelApp.Quit
    Set excelApp = Nothing
    ADU_SaveRoleCache cacheFilePath, filePaths, templates, columnCount
    Set ADU_ListExcelTemplates = templates
    Exit Function

Failed:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error Resume Next
    Set lastCell = Nothing
    Set worksheet = Nothing
    If Not workbook Is Nothing Then workbook.Close False
    Set workbook = Nothing
    If Not excelApp Is Nothing Then excelApp.Quit
    Set excelApp = Nothing
    On Error GoTo 0
    Err.Raise failureNumber, "ADU_ListExcelTemplates", failureText
End Function

Private Function ADU_EnsureAppDataFolder() As String
    Dim fso As Object
    Dim appDataPath As String
    Dim settingsPath As String

    appDataPath = Environ$("APPDATA")
    If Len(appDataPath) = 0 Then appDataPath = Environ$("USERPROFILE") & "\AppData\Roaming"
    If Len(appDataPath) = 0 Then Err.Raise vbObjectError + 2110, "ADU_EnsureAppDataFolder", "Не найден каталог AppData текущего пользователя."
    settingsPath = appDataPath & "\ADUserFill"
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(settingsPath) Then fso.CreateFolder settingsPath
    ADU_EnsureAppDataFolder = settingsPath
End Function

Private Function ADU_LoadConfirmer(ByVal settingsFolder As String) As String
    Dim fso As Object
    Dim stream As Object

    On Error GoTo Failed
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(settingsFolder & "\" & ADU_CONFIRMER_FILE) Then Exit Function
    Set stream = fso.OpenTextFile(settingsFolder & "\" & ADU_CONFIRMER_FILE, 1, False, -1)
    ADU_LoadConfirmer = stream.ReadAll
    stream.Close
    Set stream = Nothing
    Set fso = Nothing
    Exit Function

Failed:
    On Error Resume Next
    If Not stream Is Nothing Then stream.Close
    Set stream = Nothing
    Set fso = Nothing
    Err.Clear
End Function

Private Sub ADU_SaveConfirmer(ByVal settingsFolder As String, ByVal confirmerText As String)
    Dim fso As Object
    Dim stream As Object
    Dim failureText As String

    Err.Clear
    On Error GoTo Finished
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set stream = fso.CreateTextFile(settingsFolder & "\" & ADU_CONFIRMER_FILE, True, True)
    stream.Write confirmerText
Finished:
    failureText = Err.Description
    On Error Resume Next
    If Not stream Is Nothing Then stream.Close
    Set stream = Nothing
    Set fso = Nothing
    If Len(failureText) > 0 Then
        MsgBox "Не удалось сохранить значение поля «Подтверждающий доступ» в настройках профиля." & _
               vbCrLf & failureText, vbExclamation, "Настройки макроса"
    End If
    Err.Clear
End Sub

Private Function ADU_ReasonCachePath(ByVal settingsFolder As String, ByVal requestType As Long) As String
    If requestType = ADU_REQUEST_TERMINATION Then
        ADU_ReasonCachePath = settingsFolder & "\" & ADU_REASON_CACHE_TERMINATION
    Else
        ADU_ReasonCachePath = settingsFolder & "\" & ADU_REASON_CACHE_ACCESS
    End If
End Function

Private Function ADU_ListXlsxFiles(ByVal folderPath As String) As Collection
    Dim files As New Collection
    Dim folderPrefix As String
    Dim searchPattern As String
    Dim fileName As String

    If Right$(folderPath, 1) = "\" Then
        folderPrefix = folderPath
    Else
        folderPrefix = folderPath & "\"
    End If
    searchPattern = folderPrefix & "*.xlsx"
    fileName = Dir$(searchPattern, vbNormal Or vbReadOnly Or vbHidden Or vbSystem)
    Do While Len(fileName) > 0
        If Left$(fileName, 2) <> "~$" Then files.Add folderPrefix & fileName
        fileName = Dir$()
    Loop
    Set ADU_ListXlsxFiles = files
End Function

Private Function ADU_EmptyReasonOptions() As Object
    Dim options As Object

    Set options = CreateObject("Scripting.Dictionary")
    options.CompareMode = 1
    Set ADU_EmptyReasonOptions = options
End Function

Private Sub ADU_AddReasonOption(ByVal options As Object, ByVal displayText As String, ByVal reasonText As String)
    displayText = Trim$(displayText)
    reasonText = Trim$(reasonText)
    If Len(displayText) = 0 Or Len(reasonText) = 0 Then Exit Sub
    If options.Exists(displayText) Then Exit Sub
    options.Add displayText, reasonText
End Sub

Private Function ADU_WithNoUpdateOption(ByVal options As Object) As Object
    Dim result As Object
    Dim keys As Variant
    Dim i As Long

    Set result = ADU_EmptyReasonOptions()
    result.Add ADU_REASON_NO_UPDATE, ADU_REASON_NO_UPDATE
    If options.Count > 0 Then
        keys = options.Keys
        For i = LBound(keys) To UBound(keys)
            If StrComp(CStr(keys(i)), ADU_REASON_NO_UPDATE, vbTextCompare) <> 0 Then
                result.Add CStr(keys(i)), CStr(options(keys(i)))
            End If
        Next i
    End If
    Set ADU_WithNoUpdateOption = result
End Function

Private Function ADU_LoadReasonOptions( _
    ByVal settingsFolder As String, ByVal templateFolder As String, _
    ByVal requestType As Long) As Object
    Dim filePaths As Collection
    Dim options As Object
    Dim cachePath As String

    On Error GoTo Failed
    Set filePaths = ADU_ListXlsxFiles(templateFolder)
    cachePath = ADU_ReasonCachePath(settingsFolder, requestType)
    Set options = ADU_EmptyReasonOptions()
    If Not ADU_LoadReasonCache(cachePath, filePaths, options) Then
        On Error Resume Next
        ADU_ReadReasonSheets filePaths, options
        ADU_SaveReasonCache cachePath, filePaths, options
        On Error GoTo Failed
    End If
    If options.Count = 0 Then ADU_AddReasonOption options, ADU_DEFAULT_REASON, ADU_DEFAULT_REASON
    Set ADU_LoadReasonOptions = ADU_WithNoUpdateOption(options)
    Exit Function

Failed:
    On Error Resume Next
    Set options = ADU_EmptyReasonOptions()
    ADU_AddReasonOption options, ADU_DEFAULT_REASON, ADU_DEFAULT_REASON
    Set ADU_LoadReasonOptions = ADU_WithNoUpdateOption(options)
    Err.Clear
End Function

Private Function ADU_LoadReasonCache( _
    ByVal cachePath As String, ByVal filePaths As Collection, _
    ByRef options As Object) As Boolean
    Dim fso As Object
    Dim stream As Object
    Dim fields As Variant
    Dim line As String
    Dim buildTime As Date
    Dim sourceIndex As Long
    Dim sourcePath As String

    Set options = ADU_EmptyReasonOptions()
    On Error GoTo InvalidCache
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(cachePath) Then GoTo InvalidCache
    Set stream = fso.OpenTextFile(cachePath, 1, False, -1)
    If stream.AtEndOfStream Then GoTo InvalidCache
    fields = Split(stream.ReadLine, vbTab)
    If UBound(fields) <> 1 Or fields(0) <> ADU_REASON_CACHE_HEADER Then GoTo InvalidCache
    buildTime = ADU_ParseTimestamp(fields(1))
    sourceIndex = 0
    Do While Not stream.AtEndOfStream
        line = stream.ReadLine
        If Len(line) = 0 Then GoTo InvalidCache
        fields = Split(line, vbTab)
        Select Case fields(0)
            Case "S"
                If UBound(fields) <> 2 Then GoTo InvalidCache
                sourceIndex = sourceIndex + 1
                If sourceIndex > filePaths.Count Then GoTo InvalidCache
                sourcePath = ADU_CacheUnescape(fields(1))
                If StrComp(sourcePath, CStr(filePaths(sourceIndex)), vbTextCompare) <> 0 Then GoTo InvalidCache
                If fields(2) <> ADU_FileStamp(sourcePath) Then GoTo InvalidCache
                If ADU_ParseTimestamp(fields(2)) > buildTime Then GoTo InvalidCache
            Case "O"
                If UBound(fields) <> 2 Then GoTo InvalidCache
                options.Add ADU_CacheUnescape(fields(1)), ADU_CacheUnescape(fields(2))
            Case Else
                GoTo InvalidCache
        End Select
    Loop
    If sourceIndex <> filePaths.Count Then GoTo InvalidCache
    stream.Close
    Set stream = Nothing
    ADU_LoadReasonCache = True
    Exit Function

InvalidCache:
    On Error Resume Next
    If Not stream Is Nothing Then stream.Close
    Set stream = Nothing
    Set options = ADU_EmptyReasonOptions()
    Err.Clear
End Function

Private Sub ADU_SaveReasonCache( _
    ByVal cachePath As String, ByVal filePaths As Collection, ByVal options As Object)
    Dim fso As Object
    Dim stream As Object
    Dim tempPath As String
    Dim filePath As String
    Dim keys As Variant
    Dim fileIndex As Long
    Dim keyIndex As Long
    Dim failureNumber As Long

    On Error GoTo Finished
    Set fso = CreateObject("Scripting.FileSystemObject")
    tempPath = cachePath & ".tmp"
    Set stream = fso.CreateTextFile(tempPath, True, True)
    stream.WriteLine ADU_REASON_CACHE_HEADER & vbTab & Format$(Now, "yyyymmddhhnnss")
    For fileIndex = 1 To filePaths.Count
        filePath = CStr(filePaths(fileIndex))
        stream.WriteLine "S" & vbTab & ADU_CacheEscape(filePath) & vbTab & ADU_FileStamp(filePath)
    Next fileIndex
    If options.Count > 0 Then
        keys = options.Keys
        For keyIndex = LBound(keys) To UBound(keys)
            stream.WriteLine "O" & vbTab & ADU_CacheEscape(CStr(keys(keyIndex))) & vbTab & _
                            ADU_CacheEscape(CStr(options(keys(keyIndex))))
        Next keyIndex
    End If
    stream.Close
    Set stream = Nothing
    If fso.FileExists(cachePath) Then fso.DeleteFile cachePath, True
    fso.MoveFile tempPath, cachePath
Finished:
    failureNumber = Err.Number
    On Error Resume Next
    If Not stream Is Nothing Then stream.Close
    If Not fso Is Nothing Then
        If Len(tempPath) > 0 And fso.FileExists(tempPath) Then fso.DeleteFile tempPath, True
    End If
    Set stream = Nothing
    Set fso = Nothing
    If failureNumber <> 0 Then Err.Raise failureNumber, "ADU_SaveReasonCache", _
        "Не удалось сохранить кэш обоснований в AppData."
End Sub

Private Sub ADU_ReadReasonSheets(ByVal filePaths As Collection, ByVal options As Object)
    Dim excelApp As Object
    Dim workbook As Object
    Dim worksheet As Object
    Dim lastCell As Object
    Dim filePath As String
    Dim codeText As String
    Dim reasonText As String
    Dim displayText As String
    Dim fileIndex As Long
    Dim worksheetIndex As Long
    Dim rowIndex As Long
    Dim lastRow As Long
    Dim failureNumber As Long
    Dim failureText As String

    If filePaths.Count = 0 Then Exit Sub
    On Error GoTo Failed

    Set excelApp = CreateObject("Excel.Application")
    excelApp.Visible = False
    excelApp.DisplayAlerts = False
    excelApp.AskToUpdateLinks = False
    excelApp.EnableEvents = False
    excelApp.ScreenUpdating = False
    excelApp.AutomationSecurity = 3

    For fileIndex = 1 To filePaths.Count
        filePath = CStr(filePaths(fileIndex))
        Set workbook = excelApp.Workbooks.Open(filePath, 0, True, , , , True, , , False, False, , False)

        For worksheetIndex = 1 To workbook.Worksheets.Count
            Set worksheet = workbook.Worksheets(worksheetIndex)
            If StrComp(Left$(CStr(worksheet.Name), Len(ADU_REASON_SHEET_PREFIX)), _
                       ADU_REASON_SHEET_PREFIX, vbTextCompare) = 0 Then
                Set lastCell = worksheet.Cells.Find("*", worksheet.Cells(1, 1), -4163, 2, 1, 2, False)
                If lastCell Is Nothing Then
                    lastRow = 2
                Else
                    lastRow = CLng(lastCell.Row)
                End If

                For rowIndex = 3 To lastRow
                    codeText = ADU_ExcelCellText(worksheet, rowIndex, 1)
                    reasonText = ADU_ExcelCellText(worksheet, rowIndex, 2)
                    If Len(reasonText) = 0 Then reasonText = codeText
                    If Len(reasonText) > 0 Then
                        If Len(codeText) > 0 And StrComp(codeText, reasonText, vbTextCompare) <> 0 Then
                            displayText = codeText & " — " & reasonText
                        Else
                            displayText = reasonText
                        End If
                        ADU_AddReasonOption options, displayText, reasonText
                    End If
                Next rowIndex
            End If
        Next worksheetIndex

        Set lastCell = Nothing
        Set worksheet = Nothing
        workbook.Close False
        Set workbook = Nothing
    Next fileIndex

    excelApp.Quit
    Set excelApp = Nothing
    Exit Sub

Failed:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error Resume Next
    Set lastCell = Nothing
    Set worksheet = Nothing
    If Not workbook Is Nothing Then workbook.Close False
    Set workbook = Nothing
    If Not excelApp Is Nothing Then excelApp.Quit
    Set excelApp = Nothing
    On Error GoTo 0
    Err.Raise failureNumber, "ADU_ReadReasonSheets", failureText
End Sub

Private Function ADU_LoadReferenceMap( _
    ByVal settingsFolder As String, ByVal sourceFolder As String, _
    ByVal requestType As Long, ByVal sheetPrefix As String, _
    ByVal referenceName As String) As Object
    Dim filePaths As Collection
    Dim referenceMap As Object
    Dim cachePath As String

    On Error GoTo Failed
    Set filePaths = ADU_ListXlsxFiles(sourceFolder)
    cachePath = ADU_ReferenceCachePath(settingsFolder, requestType, referenceName)
    Set referenceMap = ADU_EmptyReferenceMap()
    If Not ADU_LoadReferenceCache(cachePath, filePaths, sheetPrefix, referenceMap) Then
        On Error Resume Next
        ADU_ReadReferenceSheets filePaths, sheetPrefix, referenceMap
        ADU_SaveReferenceCache cachePath, filePaths, sheetPrefix, referenceMap
        On Error GoTo Failed
    End If
    Set ADU_LoadReferenceMap = referenceMap
    Exit Function

Failed:
    Set referenceMap = ADU_EmptyReferenceMap()
    Set ADU_LoadReferenceMap = referenceMap
    Err.Clear
End Function

Private Function ADU_ReferenceCachePath( _
    ByVal settingsFolder As String, ByVal requestType As Long, _
    ByVal referenceName As String) As String
    If requestType = ADU_REQUEST_TERMINATION Then
        ADU_ReferenceCachePath = settingsFolder & "\" & referenceName & "_termination.cache"
    Else
        ADU_ReferenceCachePath = settingsFolder & "\" & referenceName & "_access.cache"
    End If
End Function

Private Function ADU_EmptyReferenceMap() As Object
    Dim referenceMap As Object

    Set referenceMap = CreateObject("Scripting.Dictionary")
    referenceMap.CompareMode = 1
    Set ADU_EmptyReferenceMap = referenceMap
End Function

Private Function ADU_ReferenceKey(ByVal value As String) As String
    ADU_ReferenceKey = UCase$(Trim$(value))
End Function

Private Function ADU_ReferenceValue(ByVal value As String, ByVal referenceMap As Object) As String
    Dim key As String

    ADU_ReferenceValue = value
    key = ADU_ReferenceKey(value)
    If Len(key) = 0 Then Exit Function
    If referenceMap.Exists(key) Then ADU_ReferenceValue = CStr(referenceMap(key))
End Function

Private Function ADU_LoadReferenceCache( _
    ByVal cachePath As String, ByVal filePaths As Collection, _
    ByVal sheetPrefix As String, ByRef referenceMap As Object) As Boolean
    Dim fso As Object
    Dim stream As Object
    Dim fields As Variant
    Dim line As String
    Dim buildTime As Date
    Dim sourceIndex As Long
    Dim sourcePath As String

    Set referenceMap = ADU_EmptyReferenceMap()
    On Error GoTo InvalidCache
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(cachePath) Then GoTo InvalidCache
    Set stream = fso.OpenTextFile(cachePath, 1, False, -1)
    If stream.AtEndOfStream Then GoTo InvalidCache
    fields = Split(stream.ReadLine, vbTab)
    If UBound(fields) <> 2 Then GoTo InvalidCache
    If fields(0) <> ADU_REFERENCE_CACHE_HEADER Then GoTo InvalidCache
    If StrComp(CStr(fields(1)), sheetPrefix, vbTextCompare) <> 0 Then GoTo InvalidCache
    buildTime = ADU_ParseTimestamp(CStr(fields(2)))
    sourceIndex = 0
    Do While Not stream.AtEndOfStream
        line = stream.ReadLine
        If Len(line) = 0 Then GoTo InvalidCache
        fields = Split(line, vbTab)
        Select Case CStr(fields(0))
            Case "S"
                If UBound(fields) <> 2 Then GoTo InvalidCache
                sourceIndex = sourceIndex + 1
                If sourceIndex > filePaths.Count Then GoTo InvalidCache
                sourcePath = ADU_CacheUnescape(CStr(fields(1)))
                If StrComp(sourcePath, CStr(filePaths(sourceIndex)), vbTextCompare) <> 0 Then GoTo InvalidCache
                If CStr(fields(2)) <> ADU_FileStamp(sourcePath) Then GoTo InvalidCache
                If ADU_ParseTimestamp(CStr(fields(2))) > buildTime Then GoTo InvalidCache
            Case "M"
                If UBound(fields) <> 2 Then GoTo InvalidCache
                referenceMap.Add ADU_CacheUnescape(CStr(fields(1))), _
                    ADU_CacheUnescape(CStr(fields(2)))
            Case Else
                GoTo InvalidCache
        End Select
    Loop
    If sourceIndex <> filePaths.Count Then GoTo InvalidCache
    stream.Close
    Set stream = Nothing
    ADU_LoadReferenceCache = True
    Exit Function

InvalidCache:
    On Error Resume Next
    If Not stream Is Nothing Then stream.Close
    Set stream = Nothing
    Set referenceMap = ADU_EmptyReferenceMap()
    Err.Clear
End Function

Private Sub ADU_SaveReferenceCache( _
    ByVal cachePath As String, ByVal filePaths As Collection, _
    ByVal sheetPrefix As String, ByVal referenceMap As Object)
    Dim fso As Object
    Dim stream As Object
    Dim tempPath As String
    Dim filePath As String
    Dim keys As Variant
    Dim fileIndex As Long
    Dim keyIndex As Long
    Dim failureNumber As Long

    On Error GoTo Finished
    Set fso = CreateObject("Scripting.FileSystemObject")
    tempPath = cachePath & ".tmp"
    Set stream = fso.CreateTextFile(tempPath, True, True)
    stream.WriteLine ADU_REFERENCE_CACHE_HEADER & vbTab & sheetPrefix & vbTab & _
                     Format$(Now, "yyyymmddhhnnss")
    For fileIndex = 1 To filePaths.Count
        filePath = CStr(filePaths(fileIndex))
        stream.WriteLine "S" & vbTab & ADU_CacheEscape(filePath) & vbTab & ADU_FileStamp(filePath)
    Next fileIndex
    If referenceMap.Count > 0 Then
        keys = referenceMap.Keys
        For keyIndex = LBound(keys) To UBound(keys)
            stream.WriteLine "M" & vbTab & ADU_CacheEscape(CStr(keys(keyIndex))) & vbTab & _
                            ADU_CacheEscape(CStr(referenceMap(keys(keyIndex))))
        Next keyIndex
    End If
    stream.Close
    Set stream = Nothing
    If fso.FileExists(cachePath) Then fso.DeleteFile cachePath, True
    fso.MoveFile tempPath, cachePath
Finished:
    failureNumber = Err.Number
    On Error Resume Next
    If Not stream Is Nothing Then stream.Close
    If Not fso Is Nothing Then
        If Len(tempPath) > 0 And fso.FileExists(tempPath) Then fso.DeleteFile tempPath, True
    End If
    Set stream = Nothing
    Set fso = Nothing
    If failureNumber <> 0 Then Err.Raise failureNumber, "ADU_SaveReferenceCache", _
        "Не удалось сохранить кэш справочника в AppData."
End Sub

Private Sub ADU_ReadReferenceSheets( _
    ByVal filePaths As Collection, ByVal sheetPrefix As String, _
    ByVal referenceMap As Object)
    Dim excelApp As Object
    Dim workbook As Object
    Dim worksheet As Object
    Dim lastCell As Object
    Dim filePath As String
    Dim lookupText As String
    Dim displayText As String
    Dim mapKey As String
    Dim fileIndex As Long
    Dim worksheetIndex As Long
    Dim rowIndex As Long
    Dim lastRow As Long
    Dim failureNumber As Long
    Dim failureText As String

    If filePaths.Count = 0 Then Exit Sub
    On Error GoTo Failed
    Set excelApp = CreateObject("Excel.Application")
    excelApp.Visible = False
    excelApp.DisplayAlerts = False
    excelApp.AskToUpdateLinks = False
    excelApp.EnableEvents = False
    excelApp.ScreenUpdating = False
    excelApp.AutomationSecurity = 3

    For fileIndex = 1 To filePaths.Count
        filePath = CStr(filePaths(fileIndex))
        Set workbook = excelApp.Workbooks.Open(filePath, 0, True, , , , True, , , False, False, , False)
        For worksheetIndex = 1 To workbook.Worksheets.Count
            Set worksheet = workbook.Worksheets(worksheetIndex)
            If StrComp(Left$(CStr(worksheet.Name), Len(sheetPrefix)), _
                       sheetPrefix, vbTextCompare) = 0 Then
                Set lastCell = worksheet.Cells.Find("*", worksheet.Cells(1, 1), -4163, 2, 1, 2, False)
                If lastCell Is Nothing Then
                    lastRow = 2
                Else
                    lastRow = CLng(lastCell.Row)
                End If
                For rowIndex = 3 To lastRow
                    lookupText = ADU_ExcelCellText(worksheet, rowIndex, 1)
                    displayText = ADU_ExcelCellText(worksheet, rowIndex, 2)
                    mapKey = ADU_ReferenceKey(lookupText)
                    If Len(mapKey) > 0 And Len(displayText) > 0 Then
                        If Not referenceMap.Exists(mapKey) Then referenceMap.Add mapKey, displayText
                    End If
                Next rowIndex
            End If
        Next worksheetIndex
        Set lastCell = Nothing
        Set worksheet = Nothing
        workbook.Close False
        Set workbook = Nothing
    Next fileIndex
    excelApp.Quit
    Set excelApp = Nothing
    Exit Sub

Failed:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error Resume Next
    Set lastCell = Nothing
    Set worksheet = Nothing
    If Not workbook Is Nothing Then workbook.Close False
    Set workbook = Nothing
    If Not excelApp Is Nothing Then excelApp.Quit
    Set excelApp = Nothing
    On Error GoTo 0
    Err.Raise failureNumber, "ADU_ReadReferenceSheets", failureText
End Sub

Private Function ADU_DisabledFilter(ByVal filterDisabled As Boolean) As String
    If filterDisabled Then ADU_DisabledFilter = "(!(userAccountControl:1.2.840.113556.1.4.803:=2))"
End Function

Private Function ADU_StateFlag(ByVal value As Boolean) As String
    If value Then
        ADU_StateFlag = "1"
    Else
        ADU_StateFlag = "0"
    End If
End Function

Private Sub ADU_SaveRunState( _
    ByVal settingsFolder As String, ByVal requestType As Long, _
    ByVal fillFromAD As Boolean, ByVal replaceExisting As Boolean, _
    ByVal appendRoles As Boolean, ByVal generateContents As Boolean, _
    ByVal filterDisabled As Boolean, ByVal templateName As String, _
    ByVal basisText As String, ByVal employeeFilePath As String)
    Dim fso As Object
    Dim stream As Object
    Dim statePath As String

    On Error GoTo Finished
    statePath = settingsFolder & "\" & ADU_RUN_STATE_FILE
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set stream = fso.CreateTextFile(statePath, True, True)
    stream.WriteLine ADU_RUN_STATE_HEADER
    stream.WriteLine "saved=" & Format$(Now, "yyyymmddhhnnss")
    stream.WriteLine "request=" & CStr(requestType)
    stream.WriteLine "fillAD=" & ADU_StateFlag(fillFromAD)
    stream.WriteLine "replace=" & ADU_StateFlag(replaceExisting)
    stream.WriteLine "append=" & ADU_StateFlag(appendRoles)
    stream.WriteLine "contents=" & ADU_StateFlag(generateContents)
    stream.WriteLine "filterdisabled=" & ADU_StateFlag(filterDisabled)
    stream.WriteLine "template=" & ADU_CacheEscape(templateName)
    stream.WriteLine "basis=" & ADU_CacheEscape(basisText)
    stream.WriteLine "employeefile=" & ADU_CacheEscape(employeeFilePath)
Finished:
    On Error Resume Next
    If Not stream Is Nothing Then stream.Close
    Set stream = Nothing
    Set fso = Nothing
    Err.Clear
End Sub

Private Function ADU_LoadRunState( _
    ByVal settingsFolder As String, ByVal requestType As Long, _
    ByRef stateText As String) As Boolean
    Dim fso As Object
    Dim stream As Object
    Dim statePath As String
    Dim line As String
    Dim fields As Variant
    Dim savedAt As Date
    Dim savedRequest As Long
    Dim fillFlag As String
    Dim replaceFlag As String
    Dim appendFlag As String
    Dim contentsFlag As String
    Dim filterFlag As String
    Dim templateName As String
    Dim basisText As String
    Dim employeeFilePath As String
    Dim ageMinutes As Long

    stateText = ""
    On Error GoTo InvalidState
    statePath = settingsFolder & "\" & ADU_RUN_STATE_FILE
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(statePath) Then GoTo InvalidState
    Set stream = fso.OpenTextFile(statePath, 1, False, -1)
    If stream.AtEndOfStream Then GoTo InvalidState
    If stream.ReadLine <> ADU_RUN_STATE_HEADER Then GoTo InvalidState
    Do While Not stream.AtEndOfStream
        line = stream.ReadLine
        fields = Split(line, "=", 2)
        If UBound(fields) = 1 Then
            Select Case LCase$(Trim$(CStr(fields(0))))
                Case "saved": savedAt = ADU_ParseTimestamp(CStr(fields(1)))
                Case "request": savedRequest = CLng(fields(1))
                Case "fillad": fillFlag = CStr(fields(1))
                Case "replace": replaceFlag = CStr(fields(1))
                Case "append": appendFlag = CStr(fields(1))
                Case "contents": contentsFlag = CStr(fields(1))
                Case "filterdisabled": filterFlag = CStr(fields(1))
                Case "template": templateName = CStr(fields(1))
                Case "basis": basisText = CStr(fields(1))
                Case "employeefile": employeeFilePath = CStr(fields(1))
            End Select
        End If
    Loop
    stream.Close
    Set stream = Nothing
    If savedRequest <> requestType Then GoTo InvalidState
    If savedAt = 0 Then GoTo InvalidState
    ageMinutes = DateDiff("n", savedAt, Now)
    If ageMinutes < 0 Or ageMinutes > ADU_RUN_STATE_MINUTES Then GoTo InvalidState

    stateText = "fillAD=" & fillFlag & vbCrLf & _
                "replace=" & replaceFlag & vbCrLf & _
                "append=" & appendFlag & vbCrLf & _
                "contents=" & contentsFlag & vbCrLf & _
                "filterdisabled=" & filterFlag & vbCrLf & _
                "template=" & templateName & vbCrLf & _
                "basis=" & basisText & vbCrLf & _
                "employeefile=" & employeeFilePath
    ADU_LoadRunState = True
    Exit Function

InvalidState:
    On Error Resume Next
    If Not stream Is Nothing Then stream.Close
    Set stream = Nothing
    Set fso = Nothing
    stateText = ""
    Err.Clear
End Function

Private Function ADU_CacheEscape(ByVal value As String) As String
    value = Replace(value, "%", "%25")
    value = Replace(value, vbTab, "%09")
    value = Replace(value, vbCr, "%0D")
    value = Replace(value, vbLf, "%0A")
    ADU_CacheEscape = value
End Function

Private Function ADU_CacheUnescape(ByVal value As String) As String
    value = Replace(value, "%0A", vbLf)
    value = Replace(value, "%0D", vbCr)
    value = Replace(value, "%09", vbTab)
    value = Replace(value, "%25", "%")
    ADU_CacheUnescape = value
End Function

Private Function ADU_FileStamp(ByVal filePath As String) As String
    ADU_FileStamp = Format$(FileDateTime(filePath), "yyyymmddhhnnss")
End Function

Private Function ADU_ParseTimestamp(ByVal value As String) As Date
    If Len(value) <> 14 Or Not IsNumeric(value) Then
        Err.Raise vbObjectError + 2111, "ADU_ParseTimestamp", "Некорректная дата сборки кэша."
    End If
    ADU_ParseTimestamp = DateSerial(CInt(Left$(value, 4)), CInt(Mid$(value, 5, 2)), _
                                    CInt(Mid$(value, 7, 2))) + _
                         TimeSerial(CInt(Mid$(value, 9, 2)), CInt(Mid$(value, 11, 2)), _
                                    CInt(Right$(value, 2)))
End Function

Private Function ADU_LoadRoleCache( _
    ByVal cachePath As String, ByVal filePaths As Collection, _
    ByVal columnCount As Long, ByRef templates As Collection, _
    ByRef templateNames As Collection) As Boolean
    Dim fso As Object
    Dim stream As Object
    Dim fields As Variant
    Dim line As String
    Dim buildTime As Date
    Dim sourceIndex As Long
    Dim templateIndex As Long
    Dim columnIndex As Long
    Dim roleValues As Variant
    Dim roleHeaders As Variant
    Dim roleRows As Collection
    Dim templateItem As Object
    Dim sourcePath As String

    On Error GoTo InvalidCache
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(cachePath) Then GoTo InvalidCache
    Set stream = fso.OpenTextFile(cachePath, 1, False, -1)
    If stream.AtEndOfStream Then GoTo InvalidCache
    fields = Split(stream.ReadLine, vbTab)
    If UBound(fields) <> 1 Or fields(0) <> ADU_ROLE_CACHE_HEADER Then GoTo InvalidCache
    buildTime = ADU_ParseTimestamp(fields(1))
    Set templates = New Collection
    Set templateNames = New Collection
    sourceIndex = 0
    Do While Not stream.AtEndOfStream
        line = stream.ReadLine
        If Len(line) = 0 Then GoTo InvalidCache
        fields = Split(line, vbTab)
        Select Case fields(0)
            Case "S"
                If UBound(fields) <> 2 Then GoTo InvalidCache
                sourceIndex = sourceIndex + 1
                If sourceIndex > filePaths.Count Then GoTo InvalidCache
                sourcePath = ADU_CacheUnescape(fields(1))
                If StrComp(sourcePath, CStr(filePaths(sourceIndex)), vbTextCompare) <> 0 Then GoTo InvalidCache
                If fields(2) <> ADU_FileStamp(sourcePath) Then GoTo InvalidCache
                If ADU_ParseTimestamp(fields(2)) > buildTime Then GoTo InvalidCache
            Case "T"
                If UBound(fields) <> 8 + columnCount Then GoTo InvalidCache
                Set templateItem = CreateObject("Scripting.Dictionary")
                Set roleRows = New Collection
                templateItem.Add "WorkbookPath", ADU_CacheUnescape(fields(1))
                templateItem.Add "WorksheetName", ADU_CacheUnescape(fields(2))
                templateItem.Add "TemplateName", ADU_CacheUnescape(fields(3))
                templateItem.Add "OST", ADU_CacheUnescape(fields(4))
                templateItem.Add "Department", ADU_CacheUnescape(fields(5))
                templateItem.Add "DisplayName", ADU_CacheUnescape(fields(6))
                templateItem.Add "Comment", ADU_CacheUnescape(fields(7))
                templateItem.Add "MRIPPath", ADU_CacheUnescape(fields(8))
                ReDim roleHeaders(0 To columnCount - 1)
                For columnIndex = 1 To columnCount
                    roleHeaders(columnIndex - 1) = ADU_CacheUnescape(fields(columnIndex + 8))
                Next columnIndex
                templateItem.Add "RoleHeaders", roleHeaders
                templateItem.Add "RoleRows", roleRows
                templates.Add templateItem
                templateNames.Add CStr(templateItem.Item("DisplayName"))
            Case "R"
                If UBound(fields) <> columnCount + 1 Then GoTo InvalidCache
                templateIndex = CLng(fields(1))
                If templateIndex < 1 Or templateIndex > templates.Count Then GoTo InvalidCache
                ReDim roleValues(0 To columnCount - 1)
                For columnIndex = 1 To columnCount
                    roleValues(columnIndex - 1) = ADU_CacheUnescape(fields(columnIndex + 1))
                Next columnIndex
                Set templateItem = templates(templateIndex)
                Set roleRows = templateItem.Item("RoleRows")
                roleRows.Add roleValues
            Case Else
                GoTo InvalidCache
        End Select
    Loop
    If sourceIndex <> filePaths.Count Then GoTo InvalidCache
    stream.Close
    Set stream = Nothing
    ADU_LoadRoleCache = True
    Exit Function

InvalidCache:
    On Error Resume Next
    If Not stream Is Nothing Then stream.Close
    Set stream = Nothing
    Set templates = New Collection
    Set templateNames = New Collection
    Err.Clear
End Function

Private Sub ADU_SaveRoleCache( _
    ByVal cachePath As String, ByVal filePaths As Collection, _
    ByVal templates As Collection, ByVal columnCount As Long)
    Dim fso As Object
    Dim stream As Object
    Dim tempPath As String
    Dim filePath As String
    Dim templateItem As Object
    Dim roleRows As Collection
    Dim roleValues As Variant
    Dim roleHeaders As Variant
    Dim fileIndex As Long
    Dim templateIndex As Long
    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim failureNumber As Long
    Dim record As String

    On Error GoTo Finished
    Set fso = CreateObject("Scripting.FileSystemObject")
    tempPath = cachePath & ".tmp"
    Set stream = fso.CreateTextFile(tempPath, True, True)
    stream.WriteLine ADU_ROLE_CACHE_HEADER & vbTab & Format$(Now, "yyyymmddhhnnss")
    For fileIndex = 1 To filePaths.Count
        filePath = CStr(filePaths(fileIndex))
        stream.WriteLine "S" & vbTab & ADU_CacheEscape(filePath) & vbTab & ADU_FileStamp(filePath)
    Next fileIndex
    For templateIndex = 1 To templates.Count
        Set templateItem = templates(templateIndex)
        record = "T" & vbTab & _
                 ADU_CacheEscape(CStr(templateItem.Item("WorkbookPath"))) & vbTab & _
                 ADU_CacheEscape(CStr(templateItem.Item("WorksheetName"))) & vbTab & _
                 ADU_CacheEscape(CStr(templateItem.Item("TemplateName"))) & vbTab & _
                 ADU_CacheEscape(CStr(templateItem.Item("OST"))) & vbTab & _
                 ADU_CacheEscape(CStr(templateItem.Item("Department"))) & vbTab & _
                 ADU_CacheEscape(CStr(templateItem.Item("DisplayName"))) & vbTab & _
                 ADU_CacheEscape(CStr(templateItem.Item("Comment"))) & vbTab & _
                 ADU_CacheEscape(CStr(templateItem.Item("MRIPPath")))
        roleHeaders = templateItem.Item("RoleHeaders")
        For columnIndex = 0 To columnCount - 1
            record = record & vbTab & ADU_CacheEscape(CStr(roleHeaders(columnIndex)))
        Next columnIndex
        stream.WriteLine record
        Set roleRows = templateItem.Item("RoleRows")
        For rowIndex = 1 To roleRows.Count
            roleValues = roleRows(rowIndex)
            record = "R" & vbTab & CStr(templateIndex)
            For columnIndex = 0 To columnCount - 1
                record = record & vbTab & ADU_CacheEscape(CStr(roleValues(columnIndex)))
            Next columnIndex
            stream.WriteLine record
        Next rowIndex
    Next templateIndex
    stream.Close
    Set stream = Nothing
    If fso.FileExists(cachePath) Then fso.DeleteFile cachePath, True
    fso.MoveFile tempPath, cachePath
Finished:
    failureNumber = Err.Number
    On Error Resume Next
    If Not stream Is Nothing Then stream.Close
    If Not fso Is Nothing Then
        If Len(tempPath) > 0 And fso.FileExists(tempPath) Then fso.DeleteFile tempPath, True
    End If
    Set stream = Nothing
    Set fso = Nothing
    If failureNumber <> 0 Then Err.Raise failureNumber, "ADU_SaveRoleCache", _
        "Не удалось сохранить кэш ролей в AppData."
End Sub

Private Function ADU_ExcelTemplateHeadersMatch( _
    ByVal worksheet As Object, ByVal commentColumn As Long) As Boolean
    Dim commentHeader As String

    If StrComp(Trim$(ADU_ExcelCellText(worksheet, 2, 1)), "Имя_Шаблона", vbTextCompare) <> 0 Then Exit Function
    If StrComp(Trim$(ADU_ExcelCellText(worksheet, 2, 2)), "ОСТ", vbTextCompare) <> 0 Then Exit Function
    If StrComp(Trim$(ADU_ExcelCellText(worksheet, 2, 3)), "Отдел", vbTextCompare) <> 0 Then Exit Function
    commentHeader = Trim$(ADU_ExcelCellText(worksheet, 2, commentColumn))
    If Len(commentHeader) > 0 And StrComp(commentHeader, "Комментарий", vbTextCompare) <> 0 Then Exit Function
    ADU_ExcelTemplateHeadersMatch = True
End Function

Private Function ADU_ExcelCellText(ByVal worksheet As Object, ByVal rowIndex As Long, ByVal columnIndex As Long) As String
    Dim cellValue As Variant

    cellValue = worksheet.Cells(rowIndex, columnIndex).Value
    If IsError(cellValue) Or IsNull(cellValue) Or IsEmpty(cellValue) Then Exit Function
    ADU_ExcelCellText = Trim$(CStr(cellValue))
End Function

Private Function ADU_ExcelRoleCellText(ByVal worksheet As Object, ByVal rowIndex As Long, ByVal columnIndex As Long) As String
    Dim cellValue As Variant

    cellValue = worksheet.Cells(rowIndex, columnIndex).Value
    If IsError(cellValue) Or IsNull(cellValue) Or IsEmpty(cellValue) Then Exit Function
    ADU_ExcelRoleCellText = CStr(cellValue)
End Function

Private Function ADU_FindExcelTemplateIndex( _
    ByVal templates As Collection, ByVal filePath As String, _
    ByVal worksheetName As String, ByVal templateName As String, _
    ByVal ostName As String, ByVal departmentName As String) As Long
    Dim templateItem As Object
    Dim i As Long

    For i = 1 To templates.Count
        Set templateItem = templates(i)
        If StrComp(CStr(templateItem.Item("WorkbookPath")), filePath, vbTextCompare) = 0 _
           And StrComp(CStr(templateItem.Item("WorksheetName")), worksheetName, vbTextCompare) = 0 _
           And StrComp(CStr(templateItem.Item("TemplateName")), templateName, vbTextCompare) = 0 _
           And StrComp(CStr(templateItem.Item("OST")), ostName, vbTextCompare) = 0 _
           And StrComp(CStr(templateItem.Item("Department")), departmentName, vbTextCompare) = 0 Then
            ADU_FindExcelTemplateIndex = i
            Exit Function
        End If
    Next i
End Function

Private Function ADU_TemplateDisplayName( _
    ByVal templateName As String, ByVal ostName As String, _
    ByVal departmentName As String, ByVal fileName As String, _
    ByVal worksheetName As String) As String
    If Len(templateName) = 0 Then templateName = "Без названия"
    If Len(ostName) = 0 Then ostName = "—"
    If Len(departmentName) = 0 Then departmentName = "—"
    ADU_TemplateDisplayName = templateName & " (" & ostName & ", " & departmentName & ") — " & fileName & " / " & worksheetName
End Function

Private Sub ADU_ApplyEmployeeNames( _
    ByVal employeeTable As Table, ByVal headerRow As Long, _
    ByVal columnCount As Long, ByVal employeeNames As Collection)
    Dim existingRows As Long
    Dim rowIndex As Long
    Dim columnIndex As Long

    existingRows = ADU_CountEmployeeRows(employeeTable, headerRow, columnCount)
    Do While existingRows < employeeNames.Count
        If Not ADU_InsertTableRow(employeeTable, headerRow + existingRows, columnCount) Then
            ADU_TrimEmployeeRows employeeTable, headerRow, columnCount, existingRows
            Err.Raise vbObjectError + 2116, "ADU_ApplyEmployeeNames", _
                      "Не удалось добавить строку сотрудников с " & CStr(columnCount) & _
                      " ячейками после строки " & CStr(headerRow + existingRows) & _
                      " первой таблицы."
        End If
        existingRows = existingRows + 1
    Loop

    For rowIndex = 1 To employeeNames.Count
        If ADU_RowCellCount(employeeTable, headerRow + rowIndex) <> columnCount Then
            Err.Raise vbObjectError + 2117, "ADU_ApplyEmployeeNames", _
                      "Структура строки пользователей изменилась во время заполнения."
        End If
        For columnIndex = 1 To columnCount
            ADU_SetCellText employeeTable, headerRow + rowIndex, columnIndex, ""
        Next columnIndex
        ADU_SetCellText employeeTable, headerRow + rowIndex, 1, CStr(rowIndex)
        ADU_SetCellText employeeTable, headerRow + rowIndex, 2, CStr(employeeNames(rowIndex))
    Next rowIndex
    ADU_TrimEmployeeRows employeeTable, headerRow, columnCount, employeeNames.Count
End Sub

Private Function ADU_CountEmployeeRows( _
    ByVal employeeTable As Table, ByVal headerRow As Long, _
    ByVal columnCount As Long) As Long
    Dim rowIndex As Long

    For rowIndex = headerRow + 1 To employeeTable.Rows.Count
        If ADU_RowCellCount(employeeTable, rowIndex) <> columnCount Then Exit For
        ADU_CountEmployeeRows = ADU_CountEmployeeRows + 1
    Next rowIndex
End Function

Private Sub ADU_TrimEmployeeRows( _
    ByVal employeeTable As Table, ByVal headerRow As Long, _
    ByVal columnCount As Long, ByVal keepRows As Long)
    Dim employeeRows As Long
    Dim rowIndex As Long

    employeeRows = ADU_CountEmployeeRows(employeeTable, headerRow, columnCount)
    For rowIndex = employeeRows To keepRows + 1 Step -1
        ADU_DeleteTableRow employeeTable, headerRow + rowIndex
    Next rowIndex
End Sub

Private Sub ADU_RemoveEmptyEmployeeRows( _
    ByVal employeeTable As Table, ByVal headerRow As Long, ByVal columnCount As Long)
    Dim rowIndex As Long

    rowIndex = headerRow + 1
    Do While rowIndex <= employeeTable.Rows.Count
        If ADU_RowCellCount(employeeTable, rowIndex) <> columnCount Then Exit Do
        If Len(ADU_NormalizeSpaces(ADU_CellText(employeeTable, rowIndex, 2))) = 0 Then
            ADU_DeleteTableRow employeeTable, rowIndex
        Else
            rowIndex = rowIndex + 1
        End If
    Loop
End Sub

Private Function ADU_CountRoleRows(ByVal targetTable As Table, ByVal headerRow As Long, ByVal columnCount As Long) As Long
    Dim rowIndex As Long

    For rowIndex = headerRow + 1 To targetTable.Rows.Count
        If ADU_RowCellCount(targetTable, rowIndex) <> columnCount Then Exit For
        ADU_CountRoleRows = ADU_CountRoleRows + 1
    Next rowIndex
End Function

Private Sub ADU_ApplyRoleRows( _
    ByVal targetTable As Table, ByVal headerRow As Long, _
    ByVal columnCount As Long, ByVal roleRows As Collection, _
    ByVal appendRoles As Boolean)
    Dim existingRows As Long
    Dim requiredRows As Long
    Dim firstTemplateRow As Long
    Dim rowIndex As Long
    Dim templateIndex As Long
    Dim columnIndex As Long
    Dim rowValues As Variant
    Dim cellValue As String

    existingRows = ADU_CountRoleRows(targetTable, headerRow, columnCount)
    If appendRoles Then
        firstTemplateRow = existingRows + 1
        requiredRows = existingRows + roleRows.Count
    Else
        firstTemplateRow = 1
        requiredRows = roleRows.Count
    End If

    Do While existingRows < requiredRows
        If Not ADU_InsertTableRow(targetTable, headerRow + existingRows, columnCount) Then
            ADU_TrimRoleRows targetTable, headerRow, columnCount, existingRows
            Err.Raise vbObjectError + 2102, "ADU_ApplyRoleRows", _
                      "Не удалось добавить строку с " & CStr(columnCount) & _
                      " ячейками после строки " & CStr(headerRow + existingRows) & _
                      " таблицы ролей. Вставьте строку вручную ниже последней строки " & _
                      "блока ролей и повторите запуск."
        End If
        existingRows = existingRows + 1
    Loop

    If appendRoles Then
        For templateIndex = 1 To roleRows.Count
            rowIndex = firstTemplateRow + templateIndex - 1
            If ADU_RowCellCount(targetTable, headerRow + rowIndex) <> columnCount Then
                Err.Raise vbObjectError + 2103, "ADU_ApplyRoleRows", _
                          "Структура строк таблицы ролей изменилась во время заполнения."
            End If
            rowValues = roleRows(templateIndex)
            For columnIndex = 1 To columnCount
                ADU_SetCellText targetTable, headerRow + rowIndex, columnIndex, _
                                CStr(rowValues(columnIndex - 1))
            Next columnIndex
        Next templateIndex
    Else
        For rowIndex = 1 To existingRows
            If ADU_RowCellCount(targetTable, headerRow + rowIndex) <> columnCount Then
                Err.Raise vbObjectError + 2103, "ADU_ApplyRoleRows", _
                          "Структура строк таблицы ролей изменилась во время заполнения."
            End If
            If rowIndex <= roleRows.Count Then rowValues = roleRows(rowIndex)
            For columnIndex = 1 To columnCount
                cellValue = ""
                If rowIndex <= roleRows.Count Then cellValue = CStr(rowValues(columnIndex - 1))
                ADU_SetCellText targetTable, headerRow + rowIndex, columnIndex, cellValue
            Next columnIndex
        Next rowIndex
        ADU_TrimRoleRows targetTable, headerRow, columnCount, roleRows.Count
    End If
    ADU_RemoveEmptyRoleRows targetTable, headerRow, columnCount
End Sub

Private Function ADU_InsertTableRow( _
    ByVal targetTable As Table, ByVal afterRow As Long, _
    ByVal columnCount As Long) As Boolean
    Dim attempt As Long
    Dim rowsBefore As Long
    Dim widthBefore As Long
    Dim insertedRow As Long

    For attempt = 1 To 4
        rowsBefore = targetTable.Rows.Count
        widthBefore = ADU_RowCellCount(targetTable, afterRow + 1)
        insertedRow = ADU_TryInsertRow(targetTable, afterRow, attempt)
        If insertedRow > 0 Then
            If ADU_RowCellCount(targetTable, insertedRow) = columnCount Then
                ADU_InsertTableRow = True
                Exit Function
            End If
            If targetTable.Rows.Count = rowsBefore + 1 Then
                If insertedRow > rowsBefore _
                   Or ADU_RowCellCount(targetTable, insertedRow) <> widthBefore Then
                    ADU_DeleteTableRow targetTable, insertedRow
                End If
            End If
        End If
    Next attempt
End Function

Private Function ADU_TryInsertRow( _
    ByVal targetTable As Table, ByVal afterRow As Long, _
    ByVal attempt As Long) As Long
    Dim rowCount As Long

    On Error GoTo Failed
    rowCount = targetTable.Rows.Count
    Select Case attempt
        Case 1
            targetTable.Rows(afterRow).Select
            Selection.InsertRowsBelow 1
        Case 2
            ' Range.InsertRowsBelow в объектной модели Word отсутствует
            Exit Function
        Case 3
            ' If afterRow >= rowCount Then Exit Function
            ' targetTable.Rows.Add BeforeRow:=targetTable.Rows(afterRow + 1)
            Exit Function
        Case Else
            ' If afterRow < rowCount Then Exit Function
            ' targetTable.Rows.Add
            Exit Function
    End Select
    ADU_TryInsertRow = afterRow + 1
    Exit Function

Failed:
    Err.Clear
End Function

Private Sub ADU_DeleteTableRow(ByVal targetTable As Table, ByVal rowIndex As Long)
    On Error Resume Next
    targetTable.Rows(rowIndex).Delete
    Err.Clear
End Sub

Private Sub ADU_RemoveEmptyRoleRows( _
    ByVal targetTable As Table, ByVal headerRow As Long, ByVal columnCount As Long)
    Dim roleRows As Long
    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim rowIsEmpty As Boolean

    roleRows = ADU_CountRoleRows(targetTable, headerRow, columnCount)
    For rowIndex = roleRows To 1 Step -1
        rowIsEmpty = True
        For columnIndex = 1 To columnCount
            If Len(ADU_NormalizeSpaces(ADU_CellText( _
                targetTable, headerRow + rowIndex, columnIndex))) > 0 Then
                rowIsEmpty = False
                Exit For
            End If
        Next columnIndex
        If rowIsEmpty Then ADU_DeleteTableRow targetTable, headerRow + rowIndex
    Next rowIndex
End Sub

Private Sub ADU_TrimRoleRows( _
    ByVal targetTable As Table, ByVal headerRow As Long, _
    ByVal columnCount As Long, ByVal keepRows As Long)
    Dim roleRows As Long
    Dim rowIndex As Long

    roleRows = ADU_CountRoleRows(targetTable, headerRow, columnCount)
    For rowIndex = roleRows To keepRows + 1 Step -1
        ADU_DeleteTableRow targetTable, headerRow + rowIndex
    Next rowIndex
End Sub
