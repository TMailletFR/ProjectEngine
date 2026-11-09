Attribute VB_Name = "mod_DataSync"
Option Explicit

' Nom et mission : mod_DataSync prépare les données de calcul à partir des saisies WBS et matérialise les dépendances dans CALC.
' Responsabilité : aligner les entrées par identifiant, normaliser les options de tâche, gérer les colonnes nécessaires et éviter les réécritures de blocs inchangés.
' Entrées : tbl_WBS, schéma des colonnes localisées, analyseur commun de prédécesseurs et éventuels résultats CALC à conserver.
' Sorties : tbl_CALC synchronisée, tbl_LOGIC_LINKS reconstruite si nécessaire, validations de saisie et remise à vide des projections demandées.
' Interactions : les services de schéma et d'identité résolvent les colonnes et tâches ; les moteurs de contraintes, Gantt et courbe en S assurent leurs propres remises à vide.
' Limites : ne calcule pas les dates du réseau et ne possède pas le dessin du Gantt ; la conservation des résultats est une option de synchronisation, pas une preuve de leur validité.


'===============================================================================
' DOMAINE / DOMAIN : WBS / CALC Synchronization
'
' FR
' Synchronise les datasets canoniques WBS, CALC et LOGIC_LINKS avant le calcul.
' Ne calcule pas les dates planning et ne rend aucune vue.
'
' EN
' Synchronizes canonical WBS, CALC and LOGIC_LINKS datasets before calculation.
' Does not calculate planning dates or render views.
'
' CONTRATS / CONTRACTS : Sync_WBS_To_CALC, Planning_WBSIsEmpty, Planning_CalcSafeEmptyState, Planning_GanttSafeEmptyState, Planning_FullSafeEmptyState, Sync_Forecast_Only, RebuildLogicLinksTable
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


Private Const LOGIC_LINKS_TABLE_NAME As String = "tbl_LOGIC_LINKS"
Private Const LOGIC_LINKS_FIRST_CELL As String = "Z1"

' Prépare une table CALC compacte triée par identifiant à partir de la WBS, en écrivant les entrées par blocs seulement si elles diffèrent. Efface les anciennes sorties ou les conserve par identifiant selon l'option demandée.
Sub Sync_WBS_To_CALC(Optional ByVal preserveCalcOutputs As Boolean = False)

    Dim perfScope As clsPerfScope

    Dim wsWBS As Worksheet
    Dim wsCalc As Worksheet
    Dim tblWBS As ListObject
    Dim tblCalc As ListObject

    Dim mapCalc As Object
    Dim mapWBS As Object
    Dim wbsIdRows As Object
    Dim summaryWbsByWbs As Object

    Dim colsToCopy As Variant
    Dim colsToClear As Variant
    Dim wbsData As Variant
    Dim inputColumns As Object
    Dim missingIdRows As Object
    Dim sortedIds As Variant, retainedOutputs As Object

    Dim i As Long
    Dim r As Long
    Dim maxId As Long
    Dim targetRows As Long

    Dim idValue As Variant
    Dim idKey As String
    Dim wbsValue As String
    Dim wbsRowIndex As Long

    Dim consoleMessages As Collection
    Dim previousCalculation As XlCalculation
    Dim previousScreenUpdating As Boolean
    Dim previousEnableEvents As Boolean
    Dim previousStatusBar As Variant
    Dim applicationStateCaptured As Boolean
    Dim errorNumber As Long
    Dim errorDescription As String
    Dim resizeOperations As Long
    Dim valueBlockWrites As Long
    Dim skippedValueBlocks As Long
    Dim formatRangeWrites As Long
    Dim outputClearWrites As Long
    Dim targetedCalculations As Long

    Set perfScope = Profiler_BeginScope("Sync_WBS_To_CALC", "Excel Table Sync")

    On Error GoTo SafeExit

    Set consoleMessages = New Collection

    previousCalculation = Application.Calculation
    previousScreenUpdating = Application.ScreenUpdating
    previousEnableEvents = Application.EnableEvents
    previousStatusBar = Application.StatusBar
    applicationStateCaptured = True

    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Set wsWBS = ThisWorkbook.Worksheets("WBS")
    Set tblWBS = wsWBS.ListObjects("tbl_WBS")

    EnsureWBSTaskTypeInputSetup tblWBS
    EnsureSummaryDisplayColumnExists tblWBS, Nothing
    EnsureWBSCalendarInputSetup tblWBS

    Ensure_Calc_Infrastructure

    Set wsCalc = ThisWorkbook.Worksheets("CALC")
    Set tblCalc = wsCalc.ListObjects("tbl_CALC")

    EnsureTaskTypeColumnExists tblWBS, tblCalc
    EnsureSummaryDisplayColumnExists tblWBS, tblCalc
    EnsureCalendarColumnExists tblWBS, tblCalc
    EnsureDeadlineOutputColumnsExist tblWBS, tblCalc
    EnsureLongestPathOutputColumnsExist tblWBS, tblCalc

    Set mapCalc = CreateObject("Scripting.Dictionary")
    Set mapWBS = SchemaBuildColumnKeyMap(tblWBS, VTS_TABLE_WBS)
    Set wbsIdRows = CreateObject("Scripting.Dictionary")
    Set inputColumns = CreateObject("Scripting.Dictionary")
    Set missingIdRows = CreateObject("Scripting.Dictionary")

    colsToCopy = Array( _
        VTS_COL_WBS, _
        VTS_COL_TASK_NAME, _
        VTS_COL_TASK_TYPE, _
        VTS_COL_S, _
        VTS_COL_CAL, _
        VTS_COL_PREDECESSORS_WBS, _
        VTS_COL_BASELINE_START, _
        VTS_COL_BASELINE_DURATION, _
        VTS_COL_BASELINE_FINISH, _
        VTS_COL_ACTUAL_START, _
        VTS_COL_ACTUAL_FINISH, _
        VTS_COL_ACTUAL_DURATION, _
        VTS_COL_FORECAST_START, _
        VTS_COL_FORECAST_FINISH _
    )

    colsToClear = Array( _
        "ParentID", _
        "IsSummary", _
        "Calculated Start", _
        "Calculated Finish", _
        "Calculated Duration", _
        "Driving Logic", _
        "Error flag", _
        "ErrorMsg", _
        "Critical Path", _
        "Longest Path", _
        "Total Float", _
        "Free Float", _
        "Critical Path REX", _
        "Longest Path REX", _
        "Total Float REX", _
        "Free Float REX", _
        "Deadline Float" _
    )

    For i = 1 To tblCalc.ListColumns.Count
        mapCalc(tblCalc.ListColumns(i).Name) = i
    Next i

    If Not mapWBS.Exists(VTS_COL_ID) Then
        DataSync_AddConsoleMessage consoleMessages, "STOP", _
            "DIAG.DATASYNC.WBS_ID_MISSING"
        GoTo SafeExit
    End If

    If Not mapWBS.Exists(VTS_COL_WBS) Then
        DataSync_AddConsoleMessage consoleMessages, "STOP", _
            "DIAG.DATASYNC.WBS_WBS_MISSING"
        GoTo SafeExit
    End If

    If Not mapWBS.Exists(VTS_COL_TASK_TYPE) Then
        DataSync_AddConsoleMessage consoleMessages, "STOP", _
            "DIAG.DATASYNC.WBS_TASK_TYPE_MISSING"
        GoTo SafeExit
    End If

    If Not mapWBS.Exists(VTS_COL_S) Then
        DataSync_AddConsoleMessage consoleMessages, "STOP", _
            "DIAG.DATASYNC.WBS_S_MISSING"
        GoTo SafeExit
    End If
    If Not mapWBS.Exists(VTS_COL_PREDECESSORS_WBS) Then
        DataSync_AddConsoleMessage consoleMessages, "STOP", _
            "DIAG.DATASYNC.WBS_PREDECESSORS_MISSING"
        GoTo SafeExit
    End If

    If Not mapCalc.Exists("ID") Then
        DataSync_AddConsoleMessage consoleMessages, "STOP", _
            "DIAG.DATASYNC.CALC_ID_MISSING"
        GoTo SafeExit
    End If

    If Not mapCalc.Exists("WBS") Then
        DataSync_AddConsoleMessage consoleMessages, "STOP", _
            "DIAG.DATASYNC.CALC_WBS_MISSING"
        GoTo SafeExit
    End If

    If Not mapCalc.Exists("Task Type") Then
        DataSync_AddConsoleMessage consoleMessages, "STOP", _
            "DIAG.DATASYNC.CALC_TASK_TYPE_MISSING"
        GoTo SafeExit
    End If

    If Not mapCalc.Exists("S") Then
        DataSync_AddConsoleMessage consoleMessages, "STOP", _
            "DIAG.DATASYNC.CALC_S_MISSING"
        GoTo SafeExit
    End If
    If Not mapCalc.Exists("Predecessors WBS") Then
        DataSync_AddConsoleMessage consoleMessages, "STOP", _
            "DIAG.DATASYNC.CALC_PREDECESSORS_MISSING"
        GoTo SafeExit
    End If

    DataSync_CalculateManagedWBSFormulaRanges tblWBS, targetedCalculations
    If Not tblWBS.DataBodyRange Is Nothing Then wbsData = tblWBS.DataBodyRange.value

    maxId = DataSync_IndexWBSRows( _
        wbsData, mapWBS, wbsIdRows, consoleMessages)
    If maxId < 0 Then GoTo SafeExit

    Set summaryWbsByWbs = DataSync_BuildSummaryWbsLookupFromArray(wbsData, mapWBS)
    NormalizeWBSSummaryDisplayValues tblWBS, mapWBS, summaryWbsByWbs
    NormalizeWBSCalendarValues tblWBS, mapWBS, summaryWbsByWbs

    'The two normalization contracts may update WBS. Refresh the source buffer
    'once before constructing CALC so the observable legacy result is preserved.
    If Not tblWBS.DataBodyRange Is Nothing Then wbsData = tblWBS.DataBodyRange.value

    targetRows = wbsIdRows.Count

    If targetRows = 0 Then
        DataSync_ResizeCalcTable tblCalc, 0, resizeOperations
        GoTo SafeExit
    End If

    sortedIds = wbsIdRows.Keys
    DataSync_SortTaskIds sortedIds, LBound(sortedIds), UBound(sortedIds)
    If preserveCalcOutputs Then Set retainedOutputs = DataSync_RetainedOutputs(tblCalc, mapCalc, sortedIds, colsToClear)
    DataSync_ResizeCalcTable tblCalc, targetRows, resizeOperations

    DataSync_BuildCalcInputColumns _
        wbsData, mapWBS, mapCalc, wbsIdRows, summaryWbsByWbs, _
        targetRows, sortedIds, colsToCopy, inputColumns, missingIdRows

    DataSync_WriteCalcColumnBlocks _
        tblCalc, mapCalc, inputColumns, _
        valueBlockWrites, skippedValueBlocks

    If Not retainedOutputs Is Nothing Then
        DataSync_WriteCalcColumnBlocks tblCalc, mapCalc, retainedOutputs, valueBlockWrites, skippedValueBlocks
    End If

    DataSync_ApplyCalcInputFormats tblCalc, formatRangeWrites

    If Not preserveCalcOutputs Then
        DataSync_ClearCalcOutputColumns _
            tblCalc, mapCalc, colsToClear, outputClearWrites
    ElseIf missingIdRows.Count > 0 Then
        DataSync_ClearMissingIdOutputs _
            tblCalc, mapCalc, colsToClear, missingIdRows, outputClearWrites
    End If

SafeExit:
    errorNumber = Err.Number
    errorDescription = Err.Description

    Profiler_RecordOperation "DataSyncResizeOperations", resizeOperations, 0#
    Profiler_RecordOperation "DataSyncValueBlockWrites", valueBlockWrites, 0#
    Profiler_RecordOperation "DataSyncSkippedValueBlocks", skippedValueBlocks, 0#
    Profiler_RecordOperation "DataSyncFormatRangeWrites", formatRangeWrites, 0#
    Profiler_RecordOperation "DataSyncOutputClearWrites", outputClearWrites, 0#
    Profiler_RecordOperation "DataSyncTargetedCalculations", targetedCalculations, 0#

    If applicationStateCaptured Then
        On Error Resume Next
        Application.Calculation = previousCalculation
        Application.EnableEvents = previousEnableEvents
        Application.ScreenUpdating = previousScreenUpdating
        Application.StatusBar = previousStatusBar
        On Error GoTo 0
    End If

    If errorNumber <> 0 Then
        If consoleMessages Is Nothing Then Set consoleMessages = New Collection
        DataSync_AddConsoleMessage consoleMessages, "STOP", _
            "DIAG.DATASYNC.SYNC_ERROR", _
            TextCatalog_Arguments("Details", errorDescription)
    End If

    If Not consoleMessages Is Nothing Then
        CalcBridge_ShowPlanningConsole consoleMessages
        If consoleMessages.Count > 0 And errorNumber = 0 Then
            errorNumber = vbObjectError + 2103
            errorDescription = PlanningMessageText_Format("DIAG.DATASYNC.SYNC_REJECTED")
        End If
    End If

    If errorNumber <> 0 Then Err.Raise errorNumber, "Sync_WBS_To_CALC", errorDescription

End Sub

' Recalcule ensemble les colonnes de formules WBS gérées avant leur lecture, sans demander un recalcul complet du classeur.
Private Sub DataSync_CalculateManagedWBSFormulaRanges( _
    ByVal tblWBS As ListObject, _
    ByRef calculationCount As Long)

    Dim formulaRange As Range
    Dim columnKey As Variant
    Dim targetRange As Range

    If tblWBS Is Nothing Then Exit Sub
    If tblWBS.DataBodyRange Is Nothing Then Exit Sub

    For Each columnKey In Array( _
        VTS_COL_BASELINE_FINISH, VTS_COL_ACTUAL_DURATION, VTS_COL_CALCULATED_DURATION)
        Set targetRange = SchemaListColumn(tblWBS, VTS_TABLE_WBS, CStr(columnKey)).DataBodyRange
        If Not targetRange Is Nothing Then
            If formulaRange Is Nothing Then
                Set formulaRange = targetRange
            Else
                Set formulaRange = Union(formulaRange, targetRange)
            End If
        End If
    Next columnKey

    If Not formulaRange Is Nothing Then
        formulaRange.Calculate
        calculationCount = calculationCount + 1
    End If

End Sub

' Associe chaque identifiant de tâche valide à sa ligne WBS et refuse les doublons d'identifiant ou de code WBS. Renvoie le plus grand identifiant, ou une valeur négative en cas de rejet.
Private Function DataSync_IndexWBSRows( _
    ByVal wbsData As Variant, _
    ByVal mapWBS As Object, _
    ByVal wbsIdRows As Object, _
    ByVal consoleMessages As Collection) As Long

    Dim r As Long
    Dim idValue As Variant
    Dim idNumber As Long
    Dim idKey As String
    Dim wbsValue As String
    Dim wbsToId As Object

    DataSync_IndexWBSRows = 0
    If Not IsArray(wbsData) Then Exit Function
    Set wbsToId = CreateObject("Scripting.Dictionary")

    For r = 1 To UBound(wbsData, 1)
        idValue = wbsData(r, mapWBS(VTS_COL_ID))
        wbsValue = Replace$(Trim$(CStr(wbsData(r, mapWBS(VTS_COL_WBS)))), ",", ".")

        If Trim$(CStr(idValue)) <> "" Then
            If Not CanonicalIdentity_TryTaskId(idValue, idKey) Then
                DataSync_AddConsoleMessage consoleMessages, "STOP", _
                    "DIAG.DATASYNC.TASK_ID_INVALID", _
                    TextCatalog_Arguments("Value", CStr(idValue))
                DataSync_IndexWBSRows = -1
                Exit Function
            End If

            idNumber = CLng(idKey)
            If wbsIdRows.Exists(idKey) Then
                DataSync_AddConsoleMessage consoleMessages, "STOP", _
                    "DIAG.DATASYNC.DUPLICATE_ID", _
                    TextCatalog_Arguments("Value", CStr(idValue))
                DataSync_IndexWBSRows = -1
                Exit Function
            End If

            wbsIdRows(idKey) = r
            If idNumber > DataSync_IndexWBSRows Then DataSync_IndexWBSRows = idNumber

            If wbsValue <> "" Then
                If wbsToId.Exists(wbsValue) Then
                    DataSync_AddConsoleMessage consoleMessages, "STOP", _
                        "DIAG.DATASYNC.DUPLICATE_WBS", _
                        TextCatalog_Arguments("Value", wbsValue)
                    DataSync_IndexWBSRows = -1
                    Exit Function
                End If
                wbsToId(wbsValue) = idNumber
            End If
        End If
    Next r

End Function

' Trie numériquement les identifiants afin de stabiliser l'ordre des lignes de CALC indépendamment de leur ordre dans la WBS.
Private Sub DataSync_SortTaskIds(ByRef ids As Variant, ByVal first As Long, ByVal last As Long)
    Dim left As Long, right As Long, pivot As Long, swap As Variant
    left = first: right = last: pivot = CLng(ids((first + last) \ 2))
    Do While left <= right
        Do While CLng(ids(left)) < pivot: left = left + 1: Loop
        Do While CLng(ids(right)) > pivot: right = right - 1: Loop
        If left <= right Then
            swap = ids(left): ids(left) = ids(right): ids(right) = swap
            left = left + 1: right = right - 1
        End If
    Loop
    If first < right Then DataSync_SortTaskIds ids, first, right
    If left < last Then DataSync_SortTaskIds ids, left, last
End Sub


' Réassocie les anciennes sorties CALC aux identifiants triés lorsque la disposition change. Signale un état de calcul périmé si une tâche connue du dernier état enregistré n'a plus de sortie récupérable.
Private Function DataSync_RetainedOutputs(ByVal tbl As ListObject, ByVal columns As Object, ByVal ids As Variant, ByVal outputKeys As Variant) As Object
    Dim oldIds As Variant, oldData As Variant, values() As Variant, oldRows As Object, snapshot As Object
    Dim r As Long, key As Variant, sameLayout As Boolean, value As Variant, count As Long
    Dim result As Object
    count = UBound(ids) - LBound(ids) + 1
    sameLayout = (tbl.ListRows.Count = count)
    If sameLayout Then
        oldIds = tbl.ListColumns("ID").DataBodyRange.Value2
        For r = 1 To count
            If count = 1 Then value = oldIds Else value = oldIds(r, 1)
            If IsError(value) Then
                sameLayout = False: Exit For
            ElseIf Trim$(CStr(value)) <> CStr(ids(r - 1)) Then
                sameLayout = False: Exit For
            End If
        Next r
    End If
    If sameLayout Then Exit Function

    Set result = CreateObject("Scripting.Dictionary")
    Set oldRows = CreateObject("Scripting.Dictionary")
    If Not tbl.DataBodyRange Is Nothing Then
        oldData = tbl.DataBodyRange.Value2
        Set oldRows = Core_BuildRowById(oldData, columns)
    End If
    ' Relocation retains derived values by identity, never by physical position.
    For Each key In outputKeys
        If columns.Exists(CStr(key)) Then
            ReDim values(1 To count, 1 To 1)
            For r = 1 To count
                If oldRows.Exists(CStr(ids(r - 1))) Then values(r, 1) = oldData(CLng(oldRows(CStr(ids(r - 1)))), columns(CStr(key)))
            Next r
            result(CStr(key)) = values
        End If
    Next key
    For r = 1 To count
        If Not oldRows.Exists(CStr(ids(r - 1))) Then
            If snapshot Is Nothing Then Set snapshot = CalcState_GetSignatureByIdMap()
            If snapshot.Exists(CStr(ids(r - 1))) Then CalcState_MarkDirty
        End If
    Next r
    Set DataSync_RetainedOutputs = result
End Function


' Ajuste le nombre physique de lignes de CALC, vérifie que les lignes demandées existent et efface les anciennes données restées sous une table réduite.
Private Sub DataSync_ResizeCalcTable( _
    ByVal tblCalc As ListObject, _
    ByVal targetRows As Long, _
    ByRef resizeCount As Long)

    Dim targetRange As Range
    Dim previousRows As Long

    If tblCalc Is Nothing Then Exit Sub
    If targetRows < 0 Then targetRows = 0
    If tblCalc.ListRows.Count = targetRows Then Exit Sub
    previousRows = tblCalc.ListRows.Count

    If targetRows = 0 Then
        Do While tblCalc.ListRows.Count > 0
            tblCalc.ListRows(tblCalc.ListRows.Count).Delete
        Loop
        resizeCount = resizeCount + 1
        Exit Sub
    End If

    Set targetRange = tblCalc.HeaderRowRange.Cells(1, 1).Resize( _
        targetRows + 1, tblCalc.ListColumns.Count)
    tblCalc.Resize targetRange
    If tblCalc.ListRows.Count < targetRows Then tblCalc.ListRows.Add
    If tblCalc.ListRows.Count <> targetRows Or tblCalc.DataBodyRange Is Nothing Then
        Err.Raise 5, "DataSync_ResizeCalcTable", "CALC_RESIZE_INCOMPLETE"
    End If
    If previousRows > targetRows Then
        tblCalc.HeaderRowRange.Cells(1, 1).Offset(targetRows + 1, 0).Resize( _
            previousRows - targetRows, tblCalc.ListColumns.Count).ClearContents
    End If
    resizeCount = resizeCount + 1

End Sub

' Prépare en mémoire les colonnes d'entrée de CALC en normalisant type, visibilité de synthèse et calendrier. N'attribue pas de calendrier de travail aux parents, jalons et tâches d'effort continu.
Private Sub DataSync_BuildCalcInputColumns( _
    ByVal wbsData As Variant, _
    ByVal mapWBS As Object, _
    ByVal mapCalc As Object, _
    ByVal wbsIdRows As Object, _
    ByVal summaryWbsByWbs As Object, _
    ByVal targetRows As Long, _
    ByVal sortedIds As Variant, _
    ByVal copiedColumns As Variant, _
    ByVal inputColumns As Object, _
    ByVal missingIdRows As Object)

    Dim columnKey As Variant
    Dim calcColumnName As String
    Dim columnValues() As Variant
    Dim calcRow As Long
    Dim wbsRow As Long
    Dim taskTypeValue As String
    Dim wbsValue As String
    Dim sourceValue As Variant

    ReDim columnValues(1 To targetRows, 1 To 1)
    For calcRow = 1 To targetRows
        columnValues(calcRow, 1) = CLng(sortedIds(calcRow - 1))
    Next calcRow
    inputColumns("ID") = columnValues

    For Each columnKey In copiedColumns
        calcColumnName = SchemaColumnTitle( _
            VTS_TABLE_WBS, CStr(columnKey), VTS_LANG_EN)
        If Not mapWBS.Exists(CStr(columnKey)) _
            Or Not mapCalc.Exists(calcColumnName) Then
            GoTo NextColumn
        End If

        ReDim columnValues(1 To targetRows, 1 To 1)

        For calcRow = 1 To targetRows
            If wbsIdRows.Exists(CStr(sortedIds(calcRow - 1))) Then
                wbsRow = CLng(wbsIdRows(CStr(sortedIds(calcRow - 1))))
                sourceValue = wbsData(wbsRow, mapWBS(CStr(columnKey)))

                Select Case CStr(columnKey)
                    Case VTS_COL_WBS, VTS_COL_PREDECESSORS_WBS
                        columnValues(calcRow, 1) = CStr(sourceValue)

                    Case VTS_COL_TASK_TYPE
                        columnValues(calcRow, 1) = NormalizeTaskTypeValue(sourceValue)

                    Case VTS_COL_S
                        columnValues(calcRow, 1) = NormalizeSummaryDisplayValue(sourceValue)

                    Case VTS_COL_CAL
                        wbsValue = Replace$(Trim$(CStr(wbsData(wbsRow, mapWBS(VTS_COL_WBS)))), ",", ".")
                        taskTypeValue = UCase$(NormalizeTaskTypeValue( _
                            wbsData(wbsRow, mapWBS(VTS_COL_TASK_TYPE))))

                        If summaryWbsByWbs.Exists(wbsValue) _
                            Or taskTypeValue = "LEVEL OF EFFORT" _
                            Or taskTypeValue = "MILESTONE" Then
                            columnValues(calcRow, 1) = vbNullString
                        Else
                            columnValues(calcRow, 1) = NormalizeCalendarType(sourceValue)
                        End If

                    Case Else
                        columnValues(calcRow, 1) = sourceValue
                End Select
            Else
                columnValues(calcRow, 1) = Empty
                missingIdRows(CStr(calcRow)) = True
            End If
        Next calcRow

        inputColumns(calcColumnName) = columnValues
NextColumn:
    Next columnKey

End Sub

' Regroupe les colonnes contiguës à synchroniser pour limiter les échanges avec Excel et comparer chaque bloc avant écriture.
Private Sub DataSync_WriteCalcColumnBlocks( _
    ByVal tblCalc As ListObject, _
    ByVal mapCalc As Object, _
    ByVal inputColumns As Object, _
    ByRef writeCount As Long, _
    ByRef skippedCount As Long)

    Dim sortedNames As Variant
    Dim groupStart As Long
    Dim groupEnd As Long
    Dim i As Long
    Dim currentIndex As Long
    Dim previousIndex As Long

    If tblCalc Is Nothing Then Exit Sub
    If tblCalc.DataBodyRange Is Nothing Then Exit Sub

    sortedNames = DataSync_SortedInputColumnNames(mapCalc, inputColumns)
    groupStart = LBound(sortedNames)
    previousIndex = CLng(mapCalc(CStr(sortedNames(groupStart))))

    For i = groupStart + 1 To UBound(sortedNames)
        currentIndex = CLng(mapCalc(CStr(sortedNames(i))))
        If currentIndex <> previousIndex + 1 Then
            groupEnd = i - 1
            DataSync_WriteOneInputBlock tblCalc, mapCalc, inputColumns, _
                sortedNames, groupStart, groupEnd, writeCount, skippedCount
            groupStart = i
        End If
        previousIndex = currentIndex
    Next i

    DataSync_WriteOneInputBlock tblCalc, mapCalc, inputColumns, _
        sortedNames, groupStart, UBound(sortedNames), writeCount, skippedCount

End Sub

' Classe les noms de colonnes à écrire dans leur ordre physique dans CALC afin de former des blocs contigus.
Private Function DataSync_SortedInputColumnNames( _
    ByVal mapCalc As Object, _
    ByVal inputColumns As Object) As Variant

    Dim names() As Variant
    Dim key As Variant
    Dim i As Long
    Dim j As Long
    Dim swapValue As Variant

    ReDim names(0 To inputColumns.Count - 1)
    For Each key In inputColumns.Keys
        names(i) = CStr(key)
        i = i + 1
    Next key

    For i = LBound(names) To UBound(names) - 1
        For j = i + 1 To UBound(names)
            If CLng(mapCalc(CStr(names(j)))) < CLng(mapCalc(CStr(names(i)))) Then
                swapValue = names(i)
                names(i) = names(j)
                names(j) = swapValue
            End If
        Next j
    Next i

    DataSync_SortedInputColumnNames = names

End Function

' Assemble et compare un bloc de valeurs attendu à sa plage CALC ; écrit uniquement si une différence existe et compte l'opération.
Private Sub DataSync_WriteOneInputBlock( _
    ByVal tblCalc As ListObject, _
    ByVal mapCalc As Object, _
    ByVal inputColumns As Object, _
    ByVal sortedNames As Variant, _
    ByVal firstNameIndex As Long, _
    ByVal lastNameIndex As Long, _
    ByRef writeCount As Long, _
    ByRef skippedCount As Long)

    Dim targetRange As Range
    Dim expectedValues() As Variant
    Dim currentValues As Variant
    Dim columnValues As Variant
    Dim rowCount As Long
    Dim columnCount As Long
    Dim r As Long
    Dim c As Long
    Dim firstColumn As Long

    rowCount = tblCalc.ListRows.Count
    columnCount = lastNameIndex - firstNameIndex + 1
    firstColumn = CLng(mapCalc(CStr(sortedNames(firstNameIndex))))

    ReDim expectedValues(1 To rowCount, 1 To columnCount)
    For c = 1 To columnCount
        columnValues = inputColumns(CStr(sortedNames(firstNameIndex + c - 1)))
        For r = 1 To rowCount
            expectedValues(r, c) = columnValues(r, 1)
        Next r
    Next c

    Set targetRange = tblCalc.DataBodyRange.Cells(1, firstColumn).Resize( _
        rowCount, columnCount)
    currentValues = targetRange.value

    If DataSync_RangeValuesEqual(currentValues, expectedValues, rowCount, columnCount) Then
        skippedCount = skippedCount + 1
    Else
        targetRange.value = expectedValues
        writeCount = writeCount + 1
    End If

End Sub

' Compare les valeurs d'une plage à un tableau attendu, y compris le cas particulier d'une seule cellule, pour éviter une écriture identique.
Private Function DataSync_RangeValuesEqual( _
    ByVal currentValues As Variant, _
    ByVal expectedValues As Variant, _
    ByVal rowCount As Long, _
    ByVal columnCount As Long) As Boolean

    Dim r As Long
    Dim c As Long

    If rowCount = 1 And columnCount = 1 And Not IsArray(currentValues) Then
        DataSync_RangeValuesEqual = DataSync_ValuesEqual( _
            currentValues, expectedValues(1, 1))
        Exit Function
    End If

    For r = 1 To rowCount
        For c = 1 To columnCount
            If Not DataSync_ValuesEqual(currentValues(r, c), expectedValues(r, c)) Then
                Exit Function
            End If
        Next c
    Next r

    DataSync_RangeValuesEqual = True

End Function

' Compare deux valeurs en distinguant texte, nombres, valeurs vides, Null et erreurs Excel afin de ne pas masquer un changement de type utile.
Public Function DataSync_ValuesEqual( _
    ByVal leftValue As Variant, _
    ByVal rightValue As Variant) As Boolean

    Dim leftType As VbVarType
    Dim rightType As VbVarType

    If IsError(leftValue) Or IsError(rightValue) Then
        If IsError(leftValue) And IsError(rightValue) Then
            DataSync_ValuesEqual = ( _
                DataSync_ErrorCode(leftValue) = DataSync_ErrorCode(rightValue))
        End If
        Exit Function
    End If

    If IsNull(leftValue) Or IsNull(rightValue) Then
        DataSync_ValuesEqual = (IsNull(leftValue) And IsNull(rightValue))
        Exit Function
    End If

    If DataSync_IsBlankValue(leftValue) Or DataSync_IsBlankValue(rightValue) Then
        DataSync_ValuesEqual = ( _
            DataSync_IsBlankValue(leftValue) And DataSync_IsBlankValue(rightValue))
        Exit Function
    End If

    leftType = VarType(leftValue)
    rightType = VarType(rightValue)

    If leftType <> vbString And rightType <> vbString Then
        If IsNumeric(leftValue) And IsNumeric(rightValue) Then
            DataSync_ValuesEqual = (CDbl(leftValue) = CDbl(rightValue))
            Exit Function
        End If
    End If

    If leftType <> rightType Then Exit Function

    Select Case leftType
        Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, vbDate
            DataSync_ValuesEqual = (CDbl(leftValue) = CDbl(rightValue))
        Case vbBoolean
            DataSync_ValuesEqual = (CBool(leftValue) = CBool(rightValue))
        Case Else
            DataSync_ValuesEqual = (CStr(leftValue) = CStr(rightValue))
    End Select

End Function

' Reconnaît comme valeur vide une cellule Empty ou un texte de longueur nulle, sans assimiler zéro ou Null à une cellule vide.
Private Function DataSync_IsBlankValue(ByVal value As Variant) As Boolean

    If IsEmpty(value) Then
        DataSync_IsBlankValue = True
    ElseIf VarType(value) = vbString Then
        DataSync_IsBlankValue = (Len(CStr(value)) = 0)
    End If

End Function

' Obtient le type d'une erreur Excel pour comparer deux cellules en erreur, avec une valeur de repli si Excel ne le reconnaît pas.
Private Function DataSync_ErrorCode(ByVal errorValue As Variant) As Long

    On Error GoTo UnknownError
    DataSync_ErrorCode = CLng(Application.WorksheetFunction.Error_Type(errorValue))
    Exit Function

UnknownError:
    DataSync_ErrorCode = -1

End Function

' Applique les formats texte, date et entier aux colonnes d'entrée CALC en déléguant la vérification des formats déjà corrects.
Private Sub DataSync_ApplyCalcInputFormats( _
    ByVal tblCalc As ListObject, _
    ByRef formatWriteCount As Long)

    Dim columnName As Variant

    For Each columnName In Array( _
        "WBS", "Task Name", "Task Type", "S", "Cal", "Predecessors WBS")
        DataSync_EnsureColumnFormat tblCalc, CStr(columnName), "@", formatWriteCount
    Next columnName

    For Each columnName In Array( _
        "Baseline Start", "Baseline Finish", "Actual Start", "Actual Finish", _
        "Forecast Start", "Forecast Finish")
        DataSync_EnsureColumnFormat tblCalc, CStr(columnName), _
            "dd/mm/yyyy", formatWriteCount
    Next columnName

    For Each columnName In Array("ID", "Baseline Duration", "Actual Duration")
        DataSync_EnsureColumnFormat tblCalc, CStr(columnName), "0", formatWriteCount
    Next columnName

End Sub

' Corrige le format d'une colonne CALC existante uniquement s'il diffère du format attendu ou s'il est hétérogène.
Private Sub DataSync_EnsureColumnFormat( _
    ByVal tblCalc As ListObject, _
    ByVal columnName As String, _
    ByVal expectedFormat As String, _
    ByRef formatWriteCount As Long)

    Dim targetRange As Range
    Dim currentFormat As Variant

    If Not TableHasColumn(tblCalc, columnName) Then Exit Sub
    Set targetRange = tblCalc.ListColumns(columnName).DataBodyRange
    If targetRange Is Nothing Then Exit Sub

    currentFormat = targetRange.NumberFormat
    If IsNull(currentFormat) Or CStr(currentFormat) <> expectedFormat Then
        targetRange.NumberFormat = expectedFormat
        formatWriteCount = formatWriteCount + 1
    End If

End Sub

' Efface en une plage réunie les sorties de calcul présentes, pour préparer un recalcul qui ne doit pas réutiliser leurs anciennes valeurs.
Private Sub DataSync_ClearCalcOutputColumns( _
    ByVal tblCalc As ListObject, _
    ByVal mapCalc As Object, _
    ByVal outputColumns As Variant, _
    ByRef clearCount As Long)

    Dim columnName As Variant
    Dim targetRange As Range
    Dim clearRange As Range

    For Each columnName In outputColumns
        If mapCalc.Exists(CStr(columnName)) Then
            Set targetRange = tblCalc.ListColumns(CStr(columnName)).DataBodyRange
            If Not targetRange Is Nothing Then
                If clearRange Is Nothing Then
                    Set clearRange = targetRange
                Else
                    Set clearRange = Union(clearRange, targetRange)
                End If
            End If
        End If
    Next columnName

    If Not clearRange Is Nothing Then
        clearRange.ClearContents
        clearCount = clearCount + 1
    End If

End Sub

' Retire les sorties des seules lignes sans correspondance d'entrée, tout en conservant les autres valeurs de chaque colonne.
Private Sub DataSync_ClearMissingIdOutputs( _
    ByVal tblCalc As ListObject, _
    ByVal mapCalc As Object, _
    ByVal outputColumns As Variant, _
    ByVal missingIdRows As Object, _
    ByRef writeCount As Long)

    Dim columnName As Variant
    Dim targetRange As Range
    Dim values As Variant
    Dim rowKey As Variant
    Dim changed As Boolean
    Dim rowCount As Long

    rowCount = tblCalc.ListRows.Count
    For Each columnName In outputColumns
        If mapCalc.Exists(CStr(columnName)) Then
            Set targetRange = tblCalc.ListColumns(CStr(columnName)).DataBodyRange
            If Not targetRange Is Nothing Then
                values = targetRange.value
                changed = False

                For Each rowKey In missingIdRows.Keys
                    If rowCount = 1 And Not IsArray(values) Then
                        If Not DataSync_ValuesEqual(values, Empty) Then
                            values = Empty
                            changed = True
                        End If
                    ElseIf Not DataSync_ValuesEqual(values(CLng(rowKey), 1), Empty) Then
                        values(CLng(rowKey), 1) = Empty
                        changed = True
                    End If
                Next rowKey

                If changed Then
                    targetRange.value = values
                    writeCount = writeCount + 1
                End If
            End If
        End If
    Next columnName

End Sub

' Recense tous les codes WBS ancêtres des lignes lues afin de reconnaître les niveaux de synthèse sans parcourir les cellules.
Public Function DataSync_BuildSummaryWbsLookupFromArray( _
    ByVal wbsData As Variant, _
    ByVal mapWBS As Object) As Object

    Dim result As Object
    Dim r As Long
    Dim wbsValue As String
    Dim parentWbs As String

    Set result = CreateObject("Scripting.Dictionary")
    If Not IsArray(wbsData) Then
        Set DataSync_BuildSummaryWbsLookupFromArray = result
        Exit Function
    End If

    For r = 1 To UBound(wbsData, 1)
        wbsValue = Replace$(Trim$(CStr(wbsData(r, mapWBS(VTS_COL_WBS)))), ",", ".")
        parentWbs = GetParentWBS(wbsValue)

        Do While parentWbs <> ""
            result(parentWbs) = True
            parentWbs = GetParentWBS(parentWbs)
        Loop
    Next r

    Set DataSync_BuildSummaryWbsLookupFromArray = result

End Function

' Recherche une identité de tâche dans la WBS, avec restauration facultative des formules. Selon l'option, une erreur est propagée ou assimilée à un état vide.
Public Function Planning_WBSIsEmpty(Optional ByVal propagateErrors As Boolean = False, Optional ByVal restoreFormulas As Boolean = True) As Boolean

    Dim perfScope As clsPerfScope

    Dim wsWBS As Worksheet
    Dim tblWBS As ListObject
    Dim r As Long
    Dim map As Object, data As Variant

    Set perfScope = Profiler_BeginScope("Planning_WBSIsEmpty", "Excel Read")

    On Error GoTo FailSafe

    Set wsWBS = ThisWorkbook.Worksheets("WBS")
    Set tblWBS = wsWBS.ListObjects("tbl_WBS")
    If propagateErrors Then Set map = SchemaBuildColumnKeyMap(tblWBS, VTS_TABLE_WBS)

    If tblWBS.DataBodyRange Is Nothing Then
        Planning_WBSIsEmpty = True
        Exit Function
    End If

    If restoreFormulas Then RestoreWBSFormulaColumns tblWBS

    Planning_WBSIsEmpty = True
    If propagateErrors Then
        data = tblWBS.DataBodyRange.Value2
        For r = 1 To UBound(data, 1)
            If Len(Trim$(CStr(data(r, map(VTS_COL_ID))))) > 0 Or Len(Trim$(CStr(data(r, map(VTS_COL_WBS))))) > 0 Then
                Planning_WBSIsEmpty = False: Exit Function
            End If
        Next r
        Exit Function
    End If
    For r = 1 To tblWBS.ListRows.Count
        If WBSRowHasTaskIdentity(tblWBS, r, Nothing) Then
            Planning_WBSIsEmpty = False
            Exit Function
        End If
    Next r

    Exit Function

FailSafe:
    If propagateErrors Then Err.Raise Err.Number, Err.Source, Err.Description
    Planning_WBSIsEmpty = True

End Function

' Reconnaît un projet neuf ou entièrement remis à zéro seulement si CALC ne contient aucune ligne et si la WBS ne contient aucune identité.
Public Function Planning_IsNewOrFullyReset() As Boolean
    Dim tblCalc As ListObject
    On Error GoTo NotEmpty
    Set tblCalc = ThisWorkbook.Worksheets("CALC").ListObjects("tbl_CALC")
    If tblCalc.ListRows.Count <> 0 Then Exit Function
    Planning_IsNewOrFullyReset = Planning_WBSIsEmpty(True, False)
NotEmpty:
End Function


' Considère une ligne WBS comme renseignée dès qu'un identifiant ou un code WBS est présent, en utilisant les colonnes disponibles.
Private Function WBSRowHasTaskIdentity( _
    ByVal tblWBS As ListObject, _
    ByVal rowIndex As Long, _
    ByVal mapWBS As Object) As Boolean

    Dim perfScope As clsPerfScope

    Dim idVal As String
    Dim wbsVal As String

    Set perfScope = Profiler_BeginScope("WBSRowHasTaskIdentity", "Excel Cell Read")

    On Error GoTo SafeExit

    If tblWBS Is Nothing Then Exit Function
    If tblWBS.DataBodyRange Is Nothing Then Exit Function
    If rowIndex < 1 Or rowIndex > tblWBS.ListRows.Count Then Exit Function

    If Not mapWBS Is Nothing Then
        If mapWBS.Exists(VTS_COL_ID) Then
            idVal = Trim$(CStr(tblWBS.DataBodyRange.Cells(rowIndex, mapWBS(VTS_COL_ID)).value))
        End If
        If mapWBS.Exists(VTS_COL_WBS) Then
            wbsVal = Trim$(CStr(tblWBS.DataBodyRange.Cells(rowIndex, mapWBS(VTS_COL_WBS)).value))
        End If
    Else
        If TableHasColumn(tblWBS, SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_ID)) Then
            idVal = Trim$(CStr(SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_ID).DataBodyRange.Cells(rowIndex, 1).value))
        End If
        If TableHasColumn(tblWBS, SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_WBS)) Then
            wbsVal = Trim$(CStr(SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_WBS).DataBodyRange.Cells(rowIndex, 1).value))
        End If
    End If

    wbsVal = Replace$(wbsVal, ",", ".")
    WBSRowHasTaskIdentity = (idVal <> "" Or wbsVal <> "")

SafeExit:
End Function

' Assure l'infrastructure CALC, réaligne les contraintes sur la WBS puis supprime les lignes de calcul et de dépendances, en restaurant les réglages Excel capturés.
Public Sub Planning_CalcSafeEmptyState()

    Dim oldScreenUpdating As Boolean
    Dim oldEvents As Boolean
    Dim errorNumber As Long, errorSource As String, errorDescription As String

    On Error GoTo Failed

    oldScreenUpdating = Application.ScreenUpdating
    oldEvents = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Ensure_Calc_Infrastructure
    Import_WBS_To_Constraints

    ClearPlanningTableRows "CALC", "tbl_CALC"
    ClearPlanningTableRows "CALC", "tbl_LOGIC_LINKS"

SafeExit:
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreenUpdating
    Exit Sub

Failed:
    errorNumber = Err.Number: errorSource = Err.Source: errorDescription = Err.Description
    On Error Resume Next
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreenUpdating
    On Error GoTo 0
    Err.Raise errorNumber, errorSource, errorDescription

End Sub

' Vide l'état de calcul mémorisé et le stockage de simulation, puis délègue au Gantt sa propre remise à vide.
Public Sub Planning_GanttSafeEmptyState()

    Dim oldScreenUpdating As Boolean
    Dim oldEvents As Boolean

    On Error GoTo SafeExit

    oldScreenUpdating = Application.ScreenUpdating
    oldEvents = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    CalcState_ResetStorage
    GanttSimulation_ResetTableStorage
    Gantt_SafeEmptyState

SafeExit:
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreenUpdating

End Sub

' Enchaîne les remises à vide de CALC, du Gantt et de la courbe en S en passant par les services responsables de chacun.
Public Sub Planning_FullSafeEmptyState()

    Planning_CalcSafeEmptyState
    Planning_GanttSafeEmptyState
    SCurve_SafeEmptyState

End Sub

' Supprime toutes les lignes d'une table nommée si elle existe, sans supprimer sa feuille ni ses en-têtes.
Private Sub ClearPlanningTableRows(ByVal sheetName As String, ByVal tableName As String)

    Dim ws As Worksheet
    Dim tbl As ListObject

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    If Not ws Is Nothing Then Set tbl = ws.ListObjects(tableName)
    On Error GoTo 0

    If tbl Is Nothing Then Exit Sub

    Do While tbl.ListRows.Count > 0
        tbl.ListRows(tbl.ListRows.Count).Delete
    Loop

End Sub

' Exige la colonne de type de tâche dans la WBS et crée sa contrepartie texte dans CALC si elle manque.
Private Sub EnsureTaskTypeColumnExists( _
    ByVal tblWBS As ListObject, _
    ByVal tblCalc As ListObject)

    Dim wbsTaskTypeIndex As Long
    Dim calcTaskTypeIndex As Long
    Dim newCol As ListColumn

    If tblWBS Is Nothing Then Exit Sub
    If tblCalc Is Nothing Then Exit Sub

    '--------------------------------------------------
    ' WBS must already contain the user input column.
    '--------------------------------------------------
    wbsTaskTypeIndex = 0

    On Error Resume Next
    wbsTaskTypeIndex = SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_TASK_TYPE).Index
    On Error GoTo 0

    If wbsTaskTypeIndex <= 0 Then
        Err.Raise vbObjectError + 2301, "EnsureTaskTypeColumnExists", _
            PlanningMessageText_Format("WBS.ERROR.MISSING_TASK_TYPE_COLUMN")
    End If

    '--------------------------------------------------
    ' CALC must contain Task Type, but we must NOT insert
    ' it inside the existing table structure.
    '
    ' Reason:
    ' - The previous patch inserted Task Type after IsSummary.
    ' - That changed the internal structure/order of tbl_CALC.
    ' - Some existing analytics plumbing is clearly still sensitive
    '   to the table structure / right-side analytics area.
    '
    ' Safer rule:
    ' - If Task Type exists: do nothing.
    ' - If missing: append it at the END of tbl_CALC only.
    ' - Do not move existing columns.
    ' - Do not touch analytics columns.
    '--------------------------------------------------
    calcTaskTypeIndex = 0

    On Error Resume Next
    calcTaskTypeIndex = tblCalc.ListColumns("Task Type").Index
    On Error GoTo 0

    If calcTaskTypeIndex <= 0 Then
        Set newCol = tblCalc.ListColumns.Add
        newCol.Name = "Task Type"
    End If

    If Not tblCalc.DataBodyRange Is Nothing Then
        tblCalc.ListColumns("Task Type").DataBodyRange.NumberFormat = "@"
    End If

End Sub

' Crée au besoin les colonnes de calendrier WBS et CALC puis leur attribue un format texte.
Private Sub EnsureCalendarColumnExists( _
    ByVal tblWBS As ListObject, _
    ByVal tblCalc As ListObject)

    Dim newCol As ListColumn

    If tblWBS Is Nothing Then Exit Sub
    If tblCalc Is Nothing Then Exit Sub

    If Not TableHasColumn(tblWBS, SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_CAL)) Then
        Set newCol = tblWBS.ListColumns.Add
        newCol.Name = SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_CAL)
    End If

    If Not TableHasColumn(tblCalc, "Cal") Then
        Set newCol = tblCalc.ListColumns.Add
        newCol.Name = "Cal"
    End If

    If Not tblWBS.DataBodyRange Is Nothing Then
        SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_CAL).DataBodyRange.NumberFormat = "@"
    End If

    If Not tblCalc.DataBodyRange Is Nothing Then
        tblCalc.ListColumns("Cal").DataBodyRange.NumberFormat = "@"
    End If

End Sub

' Maintient l'échéance dans CALC et sa marge dans CALC et WBS ; supprime l'ancienne colonne de saisie Deadline de la WBS.
Private Sub EnsureDeadlineOutputColumnsExist( _
    ByVal tblWBS As ListObject, _
    ByVal tblCalc As ListObject)

    Dim colIndex As Long
    Dim newCol As ListColumn

    If tblWBS Is Nothing Then Exit Sub
    If tblCalc Is Nothing Then Exit Sub

    
    colIndex = 0
    On Error Resume Next
    colIndex = tblWBS.ListColumns("Deadline").Index
    On Error GoTo 0

    If colIndex > 0 Then
        tblWBS.ListColumns("Deadline").Delete
    End If

    colIndex = 0
    On Error Resume Next
    colIndex = SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_DEADLINE_FLOAT).Index
    On Error GoTo 0

    If colIndex <= 0 Then
        Set newCol = tblWBS.ListColumns.Add
        newCol.Name = SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_DEADLINE_FLOAT)
    End If

    colIndex = 0
    On Error Resume Next
    colIndex = tblCalc.ListColumns("Deadline").Index
    On Error GoTo 0

    If colIndex <= 0 Then
        Set newCol = tblCalc.ListColumns.Add
        newCol.Name = "Deadline"
    End If

    colIndex = 0
    On Error Resume Next
    colIndex = tblCalc.ListColumns("Deadline Float").Index
    On Error GoTo 0

    If colIndex <= 0 Then
        Set newCol = tblCalc.ListColumns.Add
        newCol.Name = "Deadline Float"
    End If

    If Not tblWBS.DataBodyRange Is Nothing Then
        SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_DEADLINE_FLOAT).DataBodyRange.NumberFormat = "0"
    End If

    If Not tblCalc.DataBodyRange Is Nothing Then
        tblCalc.ListColumns("Deadline").DataBodyRange.NumberFormat = "dd/mm/yyyy"
        tblCalc.ListColumns("Deadline Float").DataBodyRange.NumberFormat = "0"
    End If

End Sub

' Ajoute les colonnes de chemin le plus long courant et REX manquantes dans WBS et CALC, puis leur applique un format texte.
Private Sub EnsureLongestPathOutputColumnsExist( _
    ByVal tblWBS As ListObject, _
    ByVal tblCalc As ListObject)

    Dim colIndex As Long
    Dim newCol As ListColumn

    If tblWBS Is Nothing Then Exit Sub
    If tblCalc Is Nothing Then Exit Sub

    colIndex = 0
    On Error Resume Next
    colIndex = SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_LONGEST_PATH).Index
    On Error GoTo 0

    If colIndex <= 0 Then
        Set newCol = tblWBS.ListColumns.Add
        newCol.Name = SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_LONGEST_PATH)
    End If

    colIndex = 0
    On Error Resume Next
    colIndex = tblCalc.ListColumns("Longest Path").Index
    On Error GoTo 0

    If colIndex <= 0 Then
        Set newCol = tblCalc.ListColumns.Add
        newCol.Name = "Longest Path"
    End If

    colIndex = 0
    On Error Resume Next
    colIndex = SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_LONGEST_PATH_REX).Index
    On Error GoTo 0

    If colIndex <= 0 Then
        Set newCol = tblWBS.ListColumns.Add(Position:=SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_LONGEST_PATH).Index + 1)
        newCol.Name = SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_LONGEST_PATH_REX)
    End If

    colIndex = 0
    On Error Resume Next
    colIndex = tblCalc.ListColumns("Longest Path REX").Index
    On Error GoTo 0

    If colIndex <= 0 Then
        Set newCol = tblCalc.ListColumns.Add(Position:=tblCalc.ListColumns("Longest Path").Index + 1)
        newCol.Name = "Longest Path REX"
    End If

    If Not tblWBS.DataBodyRange Is Nothing Then
        SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_LONGEST_PATH).DataBodyRange.NumberFormat = "@"
        SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_LONGEST_PATH_REX).DataBodyRange.NumberFormat = "@"
    End If

    If Not tblCalc.DataBodyRange Is Nothing Then
        tblCalc.ListColumns("Longest Path").DataBodyRange.NumberFormat = "@"
        tblCalc.ListColumns("Longest Path REX").DataBodyRange.NumberFormat = "@"
    End If

End Sub

' Convertit les appellations admises en Task, Milestone ou Level of Effort, avec Task par défaut, et refuse un type inconnu.
Public Function NormalizeTaskTypeValue(ByVal rawValue As Variant) As String

    Dim s As String

    s = UCase$(Trim$(CStr(rawValue)))

    Select Case s

        Case "", "TASK", "STANDARD", "NORMAL"
            NormalizeTaskTypeValue = "Task"

        Case "MILESTONE", "MS", "JALON"
            NormalizeTaskTypeValue = "Milestone"

        Case "LEVEL OF EFFORT", "LOE", "LEVEL-OF-EFFORT", "LEVEL_OF_EFFORT"
            NormalizeTaskTypeValue = "Level of Effort"

        Case Else
        Err.Raise vbObjectError + 2302, "NormalizeTaskTypeValue", _
            PlanningMessageText_Format("WBS.ERROR.INVALID_TASK_TYPE", _
                TextCatalog_Arguments("Value", CStr(rawValue)), TextCatalog_Arguments("Value", CStr(rawValue)))

    End Select

End Function

' Recopie uniquement les dates prévisionnelles de WBS vers CALC en rapprochant les lignes par identifiant. Signale les colonnes absentes ou l'échec par la console et le résultat booléen.
Function Sync_Forecast_Only() As Boolean

    Dim wsWBS As Worksheet
    Dim wsCalc As Worksheet
    Dim tblWBS As ListObject
    Dim tblCalc As ListObject

    Dim mapWBS As Object
    Dim mapCalc As Object
    Dim wbsIdRows As Object

    Dim r As Long
    Dim idValue As Variant
    Dim idKey As String
    Dim wbsRowIndex As Long

    Dim consoleMessages As Collection
    Dim oldEvents As Boolean, oldScreenUpdating As Boolean

    oldEvents = Application.EnableEvents
    oldScreenUpdating = Application.ScreenUpdating

    On Error GoTo SafeExit

    Sync_Forecast_Only = False
    Set consoleMessages = New Collection

    Set wsWBS = ThisWorkbook.Worksheets("WBS")
    Set wsCalc = ThisWorkbook.Worksheets("CALC")

    Set tblWBS = wsWBS.ListObjects("tbl_WBS")
    Set tblCalc = wsCalc.ListObjects("tbl_CALC")

    Set mapWBS = SchemaBuildColumnKeyMap(tblWBS, VTS_TABLE_WBS)
    Set mapCalc = CreateObject("Scripting.Dictionary")
    Set wbsIdRows = CreateObject("Scripting.Dictionary")

    For r = 1 To tblCalc.ListColumns.Count
        mapCalc(tblCalc.ListColumns(r).Name) = r
    Next r

    If Not mapWBS.Exists(VTS_COL_ID) Then
        DataSync_AddConsoleMessage consoleMessages, "STOP", _
            "DIAG.DATASYNC.WBS_ID_MISSING"
        GoTo SafeExit
    End If

    If Not mapCalc.Exists("ID") Then
        DataSync_AddConsoleMessage consoleMessages, "STOP", _
            "DIAG.DATASYNC.CALC_ID_MISSING"
        GoTo SafeExit
    End If

    If Not mapWBS.Exists(VTS_COL_FORECAST_START) Then
        DataSync_AddConsoleMessage consoleMessages, "STOP", _
            "DIAG.DATASYNC.WBS_FORECAST_START_MISSING"
        GoTo SafeExit
    End If

    If Not mapWBS.Exists(VTS_COL_FORECAST_FINISH) Then
        DataSync_AddConsoleMessage consoleMessages, "STOP", _
            "DIAG.DATASYNC.WBS_FORECAST_FINISH_MISSING"
        GoTo SafeExit
    End If

    If Not mapCalc.Exists("Forecast Start") Then
        DataSync_AddConsoleMessage consoleMessages, "STOP", _
            "DIAG.DATASYNC.CALC_FORECAST_START_MISSING"
        GoTo SafeExit
    End If

    If Not mapCalc.Exists("Forecast Finish") Then
        DataSync_AddConsoleMessage consoleMessages, "STOP", _
            "DIAG.DATASYNC.CALC_FORECAST_FINISH_MISSING"
        GoTo SafeExit
    End If

    If tblCalc.DataBodyRange Is Nothing Then GoTo SafeExit
    If tblWBS.DataBodyRange Is Nothing Then GoTo SafeExit

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    For r = 1 To tblWBS.ListRows.Count
        idValue = tblWBS.DataBodyRange.Cells(r, mapWBS(VTS_COL_ID)).value
        If Trim(CStr(idValue)) <> "" Then
            idKey = CStr(idValue)
            wbsIdRows(idKey) = r
        End If
    Next r

    For r = 1 To tblCalc.ListRows.Count

        idValue = tblCalc.DataBodyRange.Cells(r, mapCalc("ID")).value

        If Trim(CStr(idValue)) <> "" Then
            idKey = CStr(idValue)

            If wbsIdRows.Exists(idKey) Then
                wbsRowIndex = wbsIdRows(idKey)

                tblCalc.DataBodyRange.Cells(r, mapCalc("Forecast Start")).value = _
                    tblWBS.DataBodyRange.Cells(wbsRowIndex, mapWBS(VTS_COL_FORECAST_START)).value

                tblCalc.DataBodyRange.Cells(r, mapCalc("Forecast Finish")).value = _
                    tblWBS.DataBodyRange.Cells(wbsRowIndex, mapWBS(VTS_COL_FORECAST_FINISH)).value
            End If
        End If

    Next r

    Sync_Forecast_Only = True

SafeExit:
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreenUpdating

    If Err.Number <> 0 Then
        If consoleMessages Is Nothing Then Set consoleMessages = New Collection
        DataSync_AddConsoleMessage consoleMessages, "STOP", _
            "DIAG.DATASYNC.FORECAST_SYNC_ERROR", _
            TextCatalog_Arguments("Details", Err.Description)
        Sync_Forecast_Only = False
    End If

    If Not consoleMessages Is Nothing Then
        CalcBridge_ShowPlanningConsole consoleMessages
    End If

End Function

' Identifie les champs de résultat autorisés par cette liste locale pour un retour vers la WBS ; n'effectue aucune écriture.
Private Function IsAllowedCalculatedPushField(ByVal fieldName As String) As Boolean

    Select Case fieldName
        Case "Calculated Start", _
             "Calculated Finish", _
             "Driving Logic", _
             "Critical Path", _
             "Longest Path", _
             "Longest Path REX", _
             "Critical Path REX", _
             "Total Float", _
             "Free Float", _
             "Total Float REX", _
             "Free Float REX", _
             "Deadline Float", _
             "Error flag", _
             "ErrorMsg"

            IsAllowedCalculatedPushField = True

        Case Else
            IsAllowedCalculatedPushField = False

    End Select

End Function

' Met les dates WBS au format choisi dans les paramètres et la marge d'échéance au format entier.
Private Sub ApplyWBSDateFormats(ByVal tblWBS As ListObject)

    Dim dateFormat As String

    On Error Resume Next

    dateFormat = Settings_GetDateNumberFormat()

    SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_BASELINE_START).DataBodyRange.NumberFormat = dateFormat
    SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_BASELINE_FINISH).DataBodyRange.NumberFormat = dateFormat
    SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_ACTUAL_START).DataBodyRange.NumberFormat = dateFormat
    SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_ACTUAL_FINISH).DataBodyRange.NumberFormat = dateFormat
    SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_FORECAST_START).DataBodyRange.NumberFormat = dateFormat
    SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_FORECAST_FINISH).DataBodyRange.NumberFormat = dateFormat
    SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_DEADLINE_FLOAT).DataBodyRange.NumberFormat = "0"
    SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_CALCULATED_START).DataBodyRange.NumberFormat = dateFormat
    SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_CALCULATED_FINISH).DataBodyRange.NumberFormat = dateFormat

    On Error GoTo 0

End Sub

' Analyse les prédécesseurs saisis avec l'analyseur commun et prépare les liens identifiés avant de remplacer la table. Refuse les références WBS introuvables et évite une réécriture si le contenu est identique.
Public Sub RebuildLogicLinksTable()

    Dim perfScope As clsPerfScope
    Dim wsWBS As Worksheet
    Dim wsCalc As Worksheet
    Dim tblWBS As ListObject
    Dim tblLinks As ListObject
    Dim mapWBS As Object
    Dim wbsToId As Object
    Dim arr As Variant
    Dim r As Long
    Dim rowCount As Long
    Dim succId As String
    Dim succWBS As String
    Dim predText As String
    Dim linksOut As Collection
    Dim allLinks As Collection
    Dim errText As String
    Dim errTextFrench As String
    Dim linkRow As Object
    Dim outArr() As Variant
    Dim outCount As Long
    Dim i As Long
    Dim consoleMessages As Collection
    Dim missingPredRefs As Collection
    Dim missingPredArguments As Object
    Dim oldEvents As Boolean, oldScreenUpdating As Boolean

    oldEvents = Application.EnableEvents
    oldScreenUpdating = Application.ScreenUpdating

    Set perfScope = Profiler_BeginScope("RebuildLogicLinksTable", "Excel Table Sync")

    On Error GoTo SafeExit

    Set consoleMessages = New Collection
    Set missingPredRefs = New Collection
    Set allLinks = New Collection

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Set wsWBS = ThisWorkbook.Worksheets("WBS")
    Set wsCalc = ThisWorkbook.Worksheets("CALC")
    Set tblWBS = wsWBS.ListObjects("tbl_WBS")
    Set tblLinks = EnsureLogicLinksTable(wsCalc)

    If tblWBS.DataBodyRange Is Nothing Then
        If Not LogicLinksTableMatchesEmpty(tblLinks) Then ClearLogicLinksTableRows tblLinks
        GoTo SafeExit
    End If

    Set mapWBS = SchemaBuildColumnKeyMap(tblWBS, VTS_TABLE_WBS)

    Set wbsToId = CanonicalIdentity_BuildWbsToIdMap(tblWBS, mapWBS)
    arr = tblWBS.DataBodyRange.value
    rowCount = UBound(arr, 1)

    For r = 1 To rowCount
        succId = Trim$(CStr(arr(r, mapWBS(VTS_COL_ID))))
        succWBS = NormalizeWBS(CStr(arr(r, mapWBS(VTS_COL_WBS))))
        predText = Trim$(CStr(arr(r, mapWBS(VTS_COL_PREDECESSORS_WBS))))

        If succId <> "" And succWBS <> "" Then
            If Not ParsePredecessorsText(succId, succWBS, predText, wbsToId, linksOut, errText, errTextFrench) Then
                DataSync_AddConsoleMessage consoleMessages, "STOP", _
                    "DIAG.DATASYNC.LOGIC_LINKS_REBUILD_ERROR", _
                    TextCatalog_Arguments("Details", errTextFrench), _
                    TextCatalog_Arguments("Details", errText)
                GoTo SafeExit
            End If

            DataSync_CollectMissingPredecessorRefs linksOut, missingPredRefs
            For i = 1 To linksOut.Count
                allLinks.Add linksOut(i)
            Next i
        End If
    Next r

    If missingPredRefs.Count > 0 Then
        Set missingPredArguments = DataSync_BuildMissingPredecessorArguments(missingPredRefs)
        If IsMacroRunActive() Then
            RequestMacroAbortKey "RebuildLogicLinksTable", _
                "DIAG.DATASYNC.MISSING_PREDECESSOR", missingPredArguments
        Else
            DataSync_AddConsoleMessage consoleMessages, "STOP", _
                "DIAG.DATASYNC.MISSING_PREDECESSOR", missingPredArguments
        End If
        GoTo SafeExit
    End If

    outCount = allLinks.Count
    If outCount <= 0 Then
        If Not LogicLinksTableMatchesEmpty(tblLinks) Then ClearLogicLinksTableRows tblLinks
        GoTo SafeExit
    End If

    ReDim outArr(1 To outCount, 1 To 7)
    For i = 1 To outCount
        Set linkRow = allLinks(i)
        outArr(i, 1) = CStr(linkRow("Succ ID"))
        outArr(i, 2) = CStr(linkRow("Succ WBS"))
        outArr(i, 3) = CStr(linkRow("Pred ID"))
        outArr(i, 4) = CStr(linkRow("Pred WBS"))
        outArr(i, 5) = CStr(linkRow("Link Type"))
        outArr(i, 6) = CLng(linkRow("Lag"))
        outArr(i, 7) = CStr(linkRow("Raw Token"))
    Next i

    If Not LogicLinksTableMatchesOutput(tblLinks, outArr, outCount) Then
        RewriteLogicLinksTable tblLinks, outArr, outCount
    End If

SafeExit:
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreenUpdating

    If Err.Number <> 0 Then
        If consoleMessages Is Nothing Then Set consoleMessages = New Collection
        DataSync_AddConsoleMessage consoleMessages, "STOP", _
            "DIAG.DATASYNC.LOGIC_LINKS_VBA_ERROR", _
            TextCatalog_Arguments("Details", Err.Description)
    End If

    If Not consoleMessages Is Nothing Then CalcBridge_ShowPlanningConsole consoleMessages

End Sub

' Retrouve ou crée la table des dépendances dans CALC et rétablit ses sept en-têtes attendus.
Private Function EnsureLogicLinksTable(ByVal wsCalc As Worksheet) As ListObject

    Dim perfScope As clsPerfScope

    Dim tbl As ListObject
    Dim headerRange As Range
    Dim fullRange As Range

    Set perfScope = Profiler_BeginScope("EnsureLogicLinksTable", "Excel Infrastructure")

    On Error Resume Next
    Set tbl = wsCalc.ListObjects(LOGIC_LINKS_TABLE_NAME)
    On Error GoTo 0

    If tbl Is Nothing Then

        Set headerRange = wsCalc.Range(LOGIC_LINKS_FIRST_CELL).Resize(1, 7)
        WriteLogicLinksHeaders headerRange

        Set fullRange = headerRange.Resize(2, 7)
        Set tbl = wsCalc.ListObjects.Add(xlSrcRange, fullRange, , xlYes)
        tbl.Name = LOGIC_LINKS_TABLE_NAME

    Else
        WriteLogicLinksHeaders tbl.HeaderRowRange
    End If

    Set EnsureLogicLinksTable = tbl

End Function

' Écrit les colonnes d'identité du successeur et du prédécesseur, le type de lien, le décalage et la saisie d'origine.
Private Sub WriteLogicLinksHeaders(ByVal headerRange As Range)

    headerRange.Cells(1, 1).value = "Succ ID"
    headerRange.Cells(1, 2).value = "Succ WBS"
    headerRange.Cells(1, 3).value = "Pred ID"
    headerRange.Cells(1, 4).value = "Pred WBS"
    headerRange.Cells(1, 5).value = "Link Type"
    headerRange.Cells(1, 6).value = "Lag"
    headerRange.Cells(1, 7).value = "Raw Token"

End Sub

' Efface le contenu des dépendances et ramène leur table à une plage comprenant les en-têtes et une ligne disponible.
Private Sub ClearLogicLinksTableRows(ByVal tbl As ListObject)

    Dim perfScope As clsPerfScope
    Dim targetRange As Range

    Set perfScope = Profiler_BeginScope("ClearLogicLinksTableRows", "Excel Table Resize")

    If tbl Is Nothing Then Exit Sub
    If Not tbl.DataBodyRange Is Nothing Then tbl.DataBodyRange.ClearContents

    Set targetRange = tbl.HeaderRowRange.Cells(1, 1).Resize(2, tbl.ListColumns.Count)
    If tbl.Range.Rows.Count <> 2 Then tbl.Resize targetRange

End Sub

' Reconnaît l'absence de liens sous forme d'un corps de table absent ou d'une unique ligne entièrement vide.
Private Function LogicLinksTableMatchesEmpty(ByVal tbl As ListObject) As Boolean

    Dim values As Variant
    Dim c As Long

    If tbl Is Nothing Then Exit Function
    If tbl.DataBodyRange Is Nothing Then
        LogicLinksTableMatchesEmpty = True
        Exit Function
    End If
    If tbl.ListRows.Count <> 1 Then Exit Function

    values = tbl.DataBodyRange.value
    For c = 1 To tbl.ListColumns.Count
        If Len(CStr(values(1, c))) > 0 Then Exit Function
    Next c

    LogicLinksTableMatchesEmpty = True

End Function

' Compare les lignes existantes aux sept champs de dépendance attendus et vérifie que les colonnes supplémentaires ne conservent pas de contenu.
Private Function LogicLinksTableMatchesOutput( _
    ByVal tbl As ListObject, _
    ByRef outArr() As Variant, _
    ByVal outCount As Long) As Boolean

    Dim currentArr As Variant
    Dim r As Long
    Dim c As Long

    If tbl Is Nothing Then Exit Function
    If outCount <= 0 Then
        LogicLinksTableMatchesOutput = LogicLinksTableMatchesEmpty(tbl)
        Exit Function
    End If
    If tbl.DataBodyRange Is Nothing Then Exit Function
    If tbl.ListRows.Count <> outCount Then Exit Function

    currentArr = tbl.DataBodyRange.value
    For r = 1 To outCount
        For c = 1 To 7
            If c = 6 Then
                If Not IsNumeric(currentArr(r, c)) Then Exit Function
                If CLng(currentArr(r, c)) <> CLng(outArr(r, c)) Then Exit Function
            ElseIf StrComp(CStr(currentArr(r, c)), CStr(outArr(r, c)), vbBinaryCompare) <> 0 Then
                Exit Function
            End If
        Next c
        For c = 8 To tbl.ListColumns.Count
            If Len(CStr(currentArr(r, c))) > 0 Then Exit Function
        Next c
    Next r

    LogicLinksTableMatchesOutput = True

End Function

' Redimensionne la table, matérialise si nécessaire la ligne encore manquante puis vérifie sa taille physique avant d'écrire les liens en bloc.
Private Sub RewriteLogicLinksTable( _
    ByVal tbl As ListObject, _
    ByRef outArr() As Variant, _
    ByVal outCount As Long)

    Dim perfScope As clsPerfScope
    Dim targetRange As Range

    Set perfScope = Profiler_BeginScope("RewriteLogicLinksTable", "Excel Table Write")

    If tbl Is Nothing Then Exit Sub

    If outCount <= 0 Then
        ClearLogicLinksTableRows tbl
        Exit Sub
    End If

    If Not tbl.DataBodyRange Is Nothing Then tbl.DataBodyRange.ClearContents

    'FR: Une table sans DataBodyRange compte encore sa ligne d'insertion dans Range.
    'EN: A table without DataBodyRange still counts its insertion row in Range.
    Set targetRange = tbl.HeaderRowRange.Cells(1, 1).Resize(outCount + 1, tbl.ListColumns.Count)
    If tbl.ListRows.Count <> outCount Then tbl.Resize targetRange

    'Resize can still leave the last row as InsertRowRange instead of a real ListRow.
    'Materialize that single missing row after the bulk resize.
    If tbl.ListRows.Count < outCount Then tbl.ListRows.Add

    If tbl.DataBodyRange Is Nothing Or tbl.ListRows.Count <> outCount Then
        Err.Raise vbObjectError + 2312, "RewriteLogicLinksTable", _
            PlanningMessageText_Format("WBS.ERROR.LOGIC_LINKS_ROWS")
    End If

    Set targetRange = tbl.DataBodyRange.Cells(1, 1).Resize(outCount, 7)
    targetRange.Columns(1).NumberFormat = "@"
    targetRange.Columns(2).NumberFormat = "@"
    targetRange.Columns(3).NumberFormat = "@"
    targetRange.Columns(4).NumberFormat = "@"
    targetRange.Columns(5).NumberFormat = "@"
    targetRange.Columns(7).NumberFormat = "@"
    targetRange.Columns(6).NumberFormat = "0"
    targetRange.value = outArr
    ApplyLogicLinksTableFormats tbl

End Sub

' Conserve les identités et expressions de lien en texte et le décalage en entier pour éviter les conversions automatiques d'Excel.
Private Sub ApplyLogicLinksTableFormats(ByVal tbl As ListObject)

    Dim perfScope As clsPerfScope

    Set perfScope = Profiler_BeginScope("ApplyLogicLinksTableFormats", "Excel Format")

    On Error Resume Next

    tbl.ListColumns("Succ ID").DataBodyRange.NumberFormat = "@"
    tbl.ListColumns("Succ WBS").DataBodyRange.NumberFormat = "@"
    tbl.ListColumns("Pred ID").DataBodyRange.NumberFormat = "@"
    tbl.ListColumns("Pred WBS").DataBodyRange.NumberFormat = "@"
    tbl.ListColumns("Link Type").DataBodyRange.NumberFormat = "@"
    tbl.ListColumns("Raw Token").DataBodyRange.NumberFormat = "@"

    tbl.ListColumns("Lag").DataBodyRange.NumberFormat = "0"

    On Error GoTo 0

End Sub

' Teste la présence d'une colonne physique avant une création ou une opération de présentation.
Private Function TableHasColumn(ByVal tbl As ListObject, ByVal columnName As String) As Boolean

    Dim perfScope As clsPerfScope

    Dim col As ListColumn

    Set perfScope = Profiler_BeginScope("TableHasColumn", "Excel Metadata")

    On Error Resume Next
    Set col = tbl.ListColumns(columnName)
    On Error GoTo 0

    TableHasColumn = Not col Is Nothing

End Function

' Normalise les types des lignes identifiées, nettoie les lignes sans identité et installe la liste de choix traduite des types de tâche.
Private Sub EnsureWBSTaskTypeInputSetup(ByVal tblWBS As ListObject)

    Dim perfScope As clsPerfScope

    Dim rng As Range
    Dim tableData As Variant
    Dim outputValues() As Variant
    Dim normalizedValue As String
    Dim rowIndex As Long
    Dim rowCount As Long
    Dim idIndex As Long
    Dim wbsIndex As Long
    Dim taskTypeIndex As Long
    Dim hasIdentity As Boolean
    Dim changed As Boolean

    Set perfScope = Profiler_BeginScope("EnsureWBSTaskTypeInputSetup", "Excel Validation")

    If tblWBS Is Nothing Then Exit Sub

    If Not TableHasColumn(tblWBS, SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_TASK_TYPE)) Then
        Err.Raise vbObjectError + 2310, "EnsureWBSTaskTypeInputSetup", _
            PlanningMessageText_Format("WBS.ERROR.MISSING_TASK_TYPE_COLUMN")
    End If

    If tblWBS.DataBodyRange Is Nothing Then Exit Sub

    Set rng = SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_TASK_TYPE).DataBodyRange
    tableData = tblWBS.DataBodyRange.value
    rowCount = tblWBS.ListRows.Count
    idIndex = SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_ID).Index
    wbsIndex = SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_WBS).Index
    taskTypeIndex = SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_TASK_TYPE).Index
    ReDim outputValues(1 To rowCount, 1 To 1)

    'Default blank cells to Task only on rows that have an ID/WBS identity.
    For rowIndex = 1 To rowCount
        hasIdentity = ( _
            Trim$(CStr(tableData(rowIndex, idIndex))) <> "" _
            Or Replace$(Trim$(CStr(tableData(rowIndex, wbsIndex))), ",", ".") <> "")

        If Not hasIdentity Then
            outputValues(rowIndex, 1) = Empty
            If Trim$(CStr(tableData(rowIndex, taskTypeIndex))) <> "" Then changed = True
        Else
            normalizedValue = NormalizeTaskTypeValue(tableData(rowIndex, taskTypeIndex))
            outputValues(rowIndex, 1) = normalizedValue

            If CStr(tableData(rowIndex, taskTypeIndex)) <> normalizedValue Then changed = True
        End If
    Next rowIndex

    If changed Then
        rng.value = outputValues
        Profiler_RecordOperation "DataSyncWbsTaskTypeBlockWrites", 1, 0#
    End If

    'Apply dropdown validation.
    With rng.Validation
        .Delete
        .Add Type:=xlValidateList, _
             AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, _
             Formula1:=TextCatalog_Get("WBS.VALIDATION.TASK_TYPE.LIST", WBS_CurrentLanguage())
        .IgnoreBlank = True
        .InCellDropdown = True
        .InputTitle = TextCatalog_Get("WBS.VALIDATION.TASK_TYPE.INPUT_TITLE", WBS_CurrentLanguage())
        .InputMessage = TextCatalog_Get("WBS.VALIDATION.TASK_TYPE.INPUT_MESSAGE", WBS_CurrentLanguage())
        .ErrorTitle = TextCatalog_Get("WBS.VALIDATION.TASK_TYPE.ERROR_TITLE", WBS_CurrentLanguage())
        .errorMessage = TextCatalog_Get("WBS.VALIDATION.TASK_TYPE.ERROR_MESSAGE", WBS_CurrentLanguage())
        .ShowInput = True
        .ShowError = False
    End With

    rng.NumberFormat = "@"

End Sub

' Assure la colonne S dans WBS et éventuellement CALC, et configure dans WBS la liste traduite de visibilité en vue synthèse.
Private Sub EnsureSummaryDisplayColumnExists( _
    ByVal tblWBS As ListObject, _
    ByVal tblCalc As ListObject)

    Dim perfScope As clsPerfScope

    Dim newCol As ListColumn
    Dim targetIndex As Long

    Set perfScope = Profiler_BeginScope("EnsureSummaryDisplayColumnExists", "Excel Infrastructure")

    If Not tblWBS Is Nothing Then
        If Not TableHasColumn(tblWBS, SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_S)) Then
            If TableHasColumn(tblWBS, SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_COMMENTS)) Then
                targetIndex = SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_COMMENTS).Index
            ElseIf TableHasColumn(tblWBS, SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_TASK_TYPE)) Then
                targetIndex = SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_TASK_TYPE).Index + 1
            Else
                targetIndex = tblWBS.ListColumns.Count + 1
            End If

            Set newCol = tblWBS.ListColumns.Add(Position:=targetIndex)
            newCol.Name = SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_S)
        End If

        If Not tblWBS.DataBodyRange Is Nothing Then
            With SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_S).DataBodyRange
                .NumberFormat = "@"
                With .Validation
                    .Delete
                    .Add Type:=xlValidateList, _
                         AlertStyle:=xlValidAlertStop, _
                         Operator:=xlBetween, _
                         Formula1:=TextCatalog_Get("WBS.VALIDATION.SUMMARY.LIST", WBS_CurrentLanguage())
                    .IgnoreBlank = True
                    .InCellDropdown = True
                    .InputTitle = TextCatalog_Get("WBS.VALIDATION.SUMMARY.INPUT_TITLE", WBS_CurrentLanguage())
                    .InputMessage = TextCatalog_Get("WBS.VALIDATION.SUMMARY.INPUT_MESSAGE", WBS_CurrentLanguage())
                    .ErrorTitle = TextCatalog_Get("WBS.VALIDATION.SUMMARY.ERROR_TITLE", WBS_CurrentLanguage())
                    .errorMessage = TextCatalog_Get("WBS.VALIDATION.SUMMARY.ERROR_MESSAGE", WBS_CurrentLanguage())
                    .ShowInput = True
                    .ShowError = False
                End With
            End With
        End If
    End If

    If Not tblCalc Is Nothing Then
        If Not TableHasColumn(tblCalc, "S") Then
            Set newCol = tblCalc.ListColumns.Add
            newCol.Name = "S"
        End If

        If Not tblCalc.DataBodyRange Is Nothing Then
            tblCalc.ListColumns("S").DataBodyRange.NumberFormat = "@"
        End If
    End If

End Sub

' Accepte uniquement une indication de visibilité vide, Y ou N, en uniformisant la casse et en refusant toute autre valeur.
Public Function NormalizeSummaryDisplayValue(ByVal rawValue As Variant) As String

    Dim txt As String

    txt = UCase$(Trim$(CStr(rawValue)))

    Select Case txt
        Case ""
            NormalizeSummaryDisplayValue = ""
        Case "Y"
            NormalizeSummaryDisplayValue = "Y"
        Case "N"
            NormalizeSummaryDisplayValue = "N"
        Case Else
        Err.Raise vbObjectError + 2311, "NormalizeSummaryDisplayValue", _
            PlanningMessageText_Format("WBS.ERROR.INVALID_SUMMARY_VALUE", _
                TextCatalog_Arguments("Value", CStr(rawValue)), TextCatalog_Arguments("Value", CStr(rawValue)))
    End Select

End Function

' Complète une visibilité absente par Y pour les parents et jalons, N pour les autres tâches, tout en respectant les choix déjà valides.
Private Sub NormalizeWBSSummaryDisplayValues( _
    ByVal tblWBS As ListObject, _
    ByVal mapWBS As Object, _
    ByVal summaryWbsByWbs As Object)

    Dim perfScope As clsPerfScope

    Dim r As Long
    Dim tableData As Variant
    Dim outputValues() As Variant
    Dim normalizedValue As String
    Dim defaultValue As String
    Dim rowCount As Long
    Dim idIndex As Long
    Dim wbsIndex As Long
    Dim taskTypeIndex As Long
    Dim summaryIndex As Long
    Dim hasIdentity As Boolean
    Dim wbsValue As String
    Dim taskTypeValue As String
    Dim changed As Boolean

    Set perfScope = Profiler_BeginScope("NormalizeWBSSummaryDisplayValues", "Excel Cell Write")

    If tblWBS Is Nothing Then Exit Sub
    If tblWBS.DataBodyRange Is Nothing Then Exit Sub
    If mapWBS Is Nothing Then Exit Sub
    If Not mapWBS.Exists(VTS_COL_S) Then Exit Sub

    tableData = tblWBS.DataBodyRange.value
    rowCount = tblWBS.ListRows.Count
    idIndex = CLng(mapWBS(VTS_COL_ID))
    wbsIndex = CLng(mapWBS(VTS_COL_WBS))
    taskTypeIndex = CLng(mapWBS(VTS_COL_TASK_TYPE))
    summaryIndex = CLng(mapWBS(VTS_COL_S))
    ReDim outputValues(1 To rowCount, 1 To 1)

    For r = 1 To rowCount
        wbsValue = Replace$(Trim$(CStr(tableData(r, wbsIndex))), ",", ".")
        hasIdentity = (Trim$(CStr(tableData(r, idIndex))) <> "" Or wbsValue <> "")

        If Not hasIdentity Then
            outputValues(r, 1) = Empty
            If Trim$(CStr(tableData(r, summaryIndex))) <> "" Then changed = True
        ElseIf Trim$(CStr(tableData(r, summaryIndex))) = "" Then
            defaultValue = "N"
            If summaryWbsByWbs.Exists(wbsValue) Then
                defaultValue = "Y"
            Else
                taskTypeValue = UCase$(NormalizeTaskTypeValue(tableData(r, taskTypeIndex)))
                If taskTypeValue = "MILESTONE" Then defaultValue = "Y"
            End If

            outputValues(r, 1) = defaultValue
            changed = True
        Else
            normalizedValue = NormalizeSummaryDisplayValue(tableData(r, summaryIndex))
            outputValues(r, 1) = normalizedValue
            If CStr(tableData(r, summaryIndex)) <> normalizedValue Then changed = True
        End If
    Next r

    If changed Then
        SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_S).DataBodyRange.value = outputValues
        Profiler_RecordOperation "DataSyncWbsSummaryBlockWrites", 1, 0#
    End If

End Sub

' Assure la colonne calendrier et y installe les choix, aides et messages de validation dans la langue WBS.
Private Sub EnsureWBSCalendarInputSetup(ByVal tblWBS As ListObject)

    Dim perfScope As clsPerfScope

    Dim rng As Range
    Dim newCol As ListColumn

    Set perfScope = Profiler_BeginScope("EnsureWBSCalendarInputSetup", "Excel Validation")

    If tblWBS Is Nothing Then Exit Sub

    If Not TableHasColumn(tblWBS, SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_CAL)) Then
        Set newCol = tblWBS.ListColumns.Add
        newCol.Name = SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_CAL)
    End If

    If tblWBS.DataBodyRange Is Nothing Then Exit Sub

    Set rng = SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_CAL).DataBodyRange

    With rng.Validation
        .Delete
        .Add Type:=xlValidateList, _
             AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, _
             Formula1:=TextCatalog_Get("WBS.VALIDATION.CALENDAR.LIST", WBS_CurrentLanguage())
        .IgnoreBlank = True
        .InCellDropdown = True
        .InputTitle = TextCatalog_Get("WBS.VALIDATION.CALENDAR.INPUT_TITLE", WBS_CurrentLanguage())
        .InputMessage = TextCatalog_Get("WBS.VALIDATION.CALENDAR.INPUT_MESSAGE", WBS_CurrentLanguage())
        .ErrorTitle = TextCatalog_Get("WBS.VALIDATION.CALENDAR.ERROR_TITLE", WBS_CurrentLanguage())
        .errorMessage = TextCatalog_Get("WBS.VALIDATION.CALENDAR.ERROR_MESSAGE", WBS_CurrentLanguage())
        .ShowInput = True
        .ShowError = False
    End With

    rng.NumberFormat = "@"

End Sub

' Normalise les calendriers saisis et attribue sept jours par défaut aux tâches ordinaires identifiées. Laisse vide le calendrier absent des parents, jalons et tâches d'effort continu.
Private Sub NormalizeWBSCalendarValues( _
    ByVal tblWBS As ListObject, _
    ByVal mapWBS As Object, _
    ByVal summaryWbsByWbs As Object)

    Dim perfScope As clsPerfScope

    Dim r As Long
    Dim tableData As Variant
    Dim outputValues() As Variant
    Dim normalizedValue As String
    Dim rowCount As Long
    Dim idIndex As Long
    Dim wbsIndex As Long
    Dim taskTypeIndex As Long
    Dim calendarIndex As Long
    Dim hasIdentity As Boolean
    Dim ignored As Boolean
    Dim wbsValue As String
    Dim taskTypeValue As String
    Dim changed As Boolean

    Set perfScope = Profiler_BeginScope("NormalizeWBSCalendarValues", "Excel Cell Write")

    If tblWBS Is Nothing Then Exit Sub
    If tblWBS.DataBodyRange Is Nothing Then Exit Sub
    If mapWBS Is Nothing Then Exit Sub
    If Not mapWBS.Exists(VTS_COL_CAL) Then Exit Sub

    tableData = tblWBS.DataBodyRange.value
    rowCount = tblWBS.ListRows.Count
    idIndex = CLng(mapWBS(VTS_COL_ID))
    wbsIndex = CLng(mapWBS(VTS_COL_WBS))
    taskTypeIndex = CLng(mapWBS(VTS_COL_TASK_TYPE))
    calendarIndex = CLng(mapWBS(VTS_COL_CAL))
    ReDim outputValues(1 To rowCount, 1 To 1)

    For r = 1 To rowCount
        wbsValue = Replace$(Trim$(CStr(tableData(r, wbsIndex))), ",", ".")
        hasIdentity = (Trim$(CStr(tableData(r, idIndex))) <> "" Or wbsValue <> "")

        If Not hasIdentity Then
            outputValues(r, 1) = Empty
            If Trim$(CStr(tableData(r, calendarIndex))) <> "" Then changed = True
        Else
            taskTypeValue = UCase$(NormalizeTaskTypeValue(tableData(r, taskTypeIndex)))
            ignored = summaryWbsByWbs.Exists(wbsValue) _
                Or taskTypeValue = "LEVEL OF EFFORT" _
                Or taskTypeValue = "MILESTONE"

            normalizedValue = NormalizeCalendarType(tableData(r, calendarIndex))
            If Trim$(CStr(tableData(r, calendarIndex))) = "" Then
                If ignored Then
                    outputValues(r, 1) = Empty
                Else
                    outputValues(r, 1) = CALENDAR_7D
                    changed = True
                End If
            Else
                outputValues(r, 1) = normalizedValue
                If CStr(tableData(r, calendarIndex)) <> normalizedValue Then changed = True
            End If
        End If
    Next r

    If changed Then
        SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_CAL).DataBodyRange.value = outputValues
        Profiler_RecordOperation "DataSyncWbsCalendarBlockWrites", 1, 0#
    End If

End Sub

' Recueille les liens dont le prédécesseur possède un code WBS mais aucun identifiant résolu, avec la tâche concernée et la saisie d'origine.
Private Sub DataSync_CollectMissingPredecessorRefs( _
    ByVal linksOut As Collection, _
    ByVal missingRefs As Collection)

    Dim linkRow As Variant
    Dim missingRow As Object
    Dim predId As String
    Dim predWbs As String
    Dim enteredToken As String

    If linksOut Is Nothing Then Exit Sub
    If missingRefs Is Nothing Then Exit Sub

    For Each linkRow In linksOut
        predId = ""
        predWbs = ""
        enteredToken = ""

        If linkRow.Exists("Pred ID") Then predId = Trim$(CStr(linkRow("Pred ID")))
        If linkRow.Exists("Pred WBS") Then predWbs = NormalizeWBS(CStr(linkRow("Pred WBS")))

        If predId = "" And predWbs <> "" Then
            If linkRow.Exists("Entered Token") Then
                enteredToken = Trim$(CStr(linkRow("Entered Token")))
            ElseIf linkRow.Exists("Raw Token") Then
                enteredToken = Trim$(CStr(linkRow("Raw Token")))
            End If

            Set missingRow = CreateObject("Scripting.Dictionary")
            missingRow("Succ ID") = CStr(linkRow("Succ ID"))
            missingRow("Succ WBS") = CStr(linkRow("Succ WBS"))
            missingRow("Entered Token") = enteredToken
            missingRow("Pred WBS") = predWbs
            missingRefs.Add missingRow
        End If
    Next linkRow

End Sub

' Prépare les listes de tâches, codes WBS et références manquantes destinées au diagnostic traduit, en limitant chacune à vingt éléments.
Private Function DataSync_BuildMissingPredecessorArguments( _
    ByVal missingRefs As Collection) As Object

    Dim idsLine As String
    Dim succWbsLine As String
    Dim tokensLine As String
    Dim predWbsLine As String

    idsLine = DataSync_BuildMissingPredInline(missingRefs, "Succ ID", 20)
    succWbsLine = DataSync_BuildMissingPredInline(missingRefs, "Succ WBS", 20)
    tokensLine = DataSync_BuildMissingPredInline(missingRefs, "Entered Token", 20)
    predWbsLine = DataSync_BuildMissingPredInline(missingRefs, "Pred WBS", 20)

    Set DataSync_BuildMissingPredecessorArguments = TextCatalog_Arguments( _
        "Ids", idsLine, _
        "Wbs", succWbsLine, _
        "Entered", tokensLine, _
        "Referenced", predWbsLine)

End Function

' Présente un champ des références manquantes sur une seule ligne et indique combien d'éléments supplémentaires ont été omis.
Private Function DataSync_BuildMissingPredInline( _
    ByVal missingRefs As Collection, _
    ByVal fieldName As String, _
    ByVal maxItems As Long) As String

    Dim result As String
    Dim item As Variant
    Dim itemText As String
    Dim countShown As Long
    Dim totalCount As Long

    result = ""
    If missingRefs Is Nothing Then
        DataSync_BuildMissingPredInline = result
        Exit Function
    End If

    totalCount = missingRefs.Count

    For Each item In missingRefs
        countShown = countShown + 1

        If countShown <= maxItems Then
            itemText = "-"
            If item.Exists(fieldName) Then itemText = CStr(item(fieldName))

            If result <> "" Then result = result & " / "
            result = result & itemText
        Else
            Exit For
        End If
    Next item

    If totalCount > maxItems Then
        result = result & " / +" & CStr(totalCount - maxItems)
    End If

    DataSync_BuildMissingPredInline = result

End Function

' Résout un message de synchronisation dans les deux langues et l'ajoute à la collection de console, avec réutilisation des arguments français si les arguments anglais sont omis.
Private Sub DataSync_AddConsoleMessage( _
    ByVal consoleMessages As Collection, _
    ByVal msgType As String, _
    ByVal messageKey As String, _
    Optional ByVal frenchArguments As Variant, _
    Optional ByVal englishArguments As Variant)

    Dim frArgs As Object
    Dim enArgs As Object

    If consoleMessages Is Nothing Then Exit Sub

    If Not IsMissing(frenchArguments) Then
        If IsObject(frenchArguments) Then Set frArgs = frenchArguments
    End If
    If Not IsMissing(englishArguments) Then
        If IsObject(englishArguments) Then Set enArgs = englishArguments
    Else
        Set enArgs = frArgs
    End If

    CalcBridge_AddConsoleMessage consoleMessages, msgType, _
        PlanningMessageText_Format(messageKey, frArgs, enArgs)

End Sub










