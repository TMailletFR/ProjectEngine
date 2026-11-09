Attribute VB_Name = "mod_Constraints"
Option Explicit

' Nom et mission : mod_Constraints maintient la feuille de saisie des contraintes et prépare leur transmission au calcul planning.
' Responsabilité : rapprocher les contraintes des tâches WBS, conserver les saisies par identifiant, valider les règles actives et présenter les aides dans la langue de la feuille.
' Entrées : tâches WBS, contraintes de début et de fin, échéances, activation et commentaires saisis dans tbl_CONSTRAINTS.
' Sorties : table de contraintes actualisée et colonnes correspondantes de CALC, avec avertissements ou erreurs de validation.
' Interactions : le schéma résout les colonnes localisées ; le catalogue fournit les textes ; le journal et la console reçoivent les diagnostics ; le moteur planning applique ensuite les contraintes.
' Limites : ne calcule pas les dates ; les contraintes de début et de fin des parents et tâches d'effort continu sont ignorées. Les échéances sont transmises séparément, même sans activation de ces contraintes.


'===============================================================================
' DOMAINE / DOMAIN : Constraints
'
' FR
' Importe les contraintes WBS, valide leurs regles et synchronise leurs colonnes vers CALC.
' Ne doit pas contourner les contrats publics des autres domaines.
'
' EN
' Imports WBS constraints, validates their rules and synchronizes their columns to CALC.
' Must not bypass public contracts owned by other domains.
'
' CONTRATS / CONTRACTS : Handle_Constraints_Change, Import_WBS_To_Constraints, Sync_Constraints_To_CALC, Sync_Constraints_To_CALC_ForWorkflow, Constraints_DeactivateAll
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Handle_Constraints_Change
'===============================================================================




Private Const CONSTRAINTS_SHEET_NAME As String = "CONSTRAINTS"
Private Const CONSTRAINTS_TABLE_NAME As String = "tbl_CONSTRAINTS"
Private Const CONSTRAINTS_TOP_LEFT As String = "A2"

Private Const WBS_SHEET_NAME As String = "WBS"
Private Const WBS_TABLE_NAME As String = "tbl_WBS"

Private gConstraintsLanguage As String

' Choisit la langue de la feuille, actualise ses listes de saisie et reconstruit la ligne d'aide, en précisant l'étape fautive si l'opération échoue.
Public Sub Constraints_ApplyLanguage(Optional ByVal languageCode As String = "")

    Dim stepName As String
    Dim ws As Worksheet
    Dim tbl As ListObject

    On Error GoTo ErrHandler

    stepName = "set runtime language"
    If Trim$(languageCode) <> "" Then
        Constraints_SetLanguage languageCode
    Else
        Constraints_SetLanguage Settings_GetOwnerLanguage("CONSTRAINTS")
    End If

    stepName = "refresh localized validations"
    Set ws = ThisWorkbook.Worksheets(CONSTRAINTS_SHEET_NAME)
    Set tbl = ws.ListObjects(CONSTRAINTS_TABLE_NAME)
    ApplyConstraintsValidation tbl
    stepName = "present help row"
    Constraints_Present tbl

    Exit Sub

ErrHandler:
    Err.Raise Err.number, "Constraints_ApplyLanguage." & stepName, Err.description

End Sub


' Distingue les champs saisis par l'utilisateur des informations recopiées du planning afin d'adapter les aides et la présentation.
Private Function Constraints_IsInput(ByVal key As String) As Boolean
    Select Case key
        Case VTS_COL_START_CONSTRAINT_TYPE, VTS_COL_START_CONSTRAINT_DATE, _
             VTS_COL_FINISH_CONSTRAINT_TYPE, VTS_COL_FINISH_CONSTRAINT_DATE, _
             VTS_COL_DEADLINE, VTS_COL_ACTIVE, VTS_COL_COMMENT
            Constraints_IsInput = True
    End Select
End Function


' Vérifie que la table commence en ligne deux et que chaque cellule d'aide porte l'indication attendue, en français ou en anglais.
Public Function Constraints_HasHelpRow(ByVal tbl As ListObject) As Boolean
    Dim key As Variant, cell As Range, status As String, language As Variant, matched As Boolean
    If tbl.HeaderRowRange.row <> 2 Then Exit Function
    For Each key In SchemaColumnKeys(VTS_TABLE_CONSTRAINTS)
        Set cell = SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, CStr(key)).Range.cells(1, 1).offset(-1)
        status = "WBS.ONBOARDING.CALCULATED"
        If Constraints_IsInput(CStr(key)) Then status = "WBS.ONBOARDING.OPTIONAL"
        matched = False
        For Each language In Array("FR", "EN")
            If CStr(cell.Value2) = TextCatalog_Get(status, CStr(language)) Then matched = True
        Next language
        If Not matched Then Exit Function
    Next key
    Constraints_HasHelpRow = True
End Function


' Réserve la première ligne aux aides traduites et distingue visuellement les colonnes automatiques des saisies. Déplace la table d'une ligne si elle occupe encore la première ligne.
Public Sub Constraints_Present(ByRef tbl As ListObject)
    Dim key As Variant, col As listColumn, automaticColumns As Range, cell As Range
    Dim status As String, helpKey As String, title As String, oldEvents As Boolean, number As Long, description As String, ws As Worksheet, phase As String
    oldEvents = Application.EnableEvents
    On Error GoTo Failed
    Application.EnableEvents = False
    Set ws = tbl.parent
    If tbl.HeaderRowRange.row = 1 Then
        phase = "move table"
        tbl.Range.Cut destination:=ws.Range("A2")
        Set tbl = ws.ListObjects(CONSTRAINTS_TABLE_NAME)
    End If
    If tbl.HeaderRowRange.row <> 2 Then Err.Raise 5, "Constraints_Present", "Unexpected Constraints header row"
    For Each key In SchemaColumnKeys(VTS_TABLE_CONSTRAINTS)
        phase = "help " & CStr(key)
        Set col = SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, CStr(key))
        phase = "cell " & CStr(key)
        Set cell = col.Range.cells(1, 1).offset(-1)
        status = "WBS.ONBOARDING.CALCULATED": helpKey = "AUTO"
        If Constraints_IsInput(CStr(key)) Then
            status = "WBS.ONBOARDING.OPTIONAL": helpKey = CStr(key)
        Else
            If automaticColumns Is Nothing Then Set automaticColumns = col.Range Else Set automaticColumns = Application.Union(automaticColumns, col.Range)
        End If
        cell.Value2 = TextCatalog_Get(status, Constraints_CurrentLanguage())
        cell.font.size = 9: cell.font.color = RGB(90, 90, 90)
        cell.HorizontalAlignment = xlCenter: cell.WrapText = False
        title = SchemaColumnTitle(VTS_TABLE_CONSTRAINTS, CStr(key), Constraints_CurrentLanguage())
        phase = "comment " & CStr(key)
        WBS_Onboarding_ApplyHelpCell cell, title & vbLf & vbLf & TextCatalog_Get("CONSTRAINTS.HELP." & helpKey, Constraints_CurrentLanguage()), Len(title)
    Next key
    tbl.HeaderRowRange.offset(-1).rowHeight = 18
    phase = "automatic palette"
    VisibleHeaders_ApplyReadOnlyStyle tbl, automaticColumns
CleanExit:
    Application.EnableEvents = oldEvents
    If number <> 0 Then On Error GoTo 0: Err.Raise number, "Constraints_Present", description
    Exit Sub
Failed:
    number = Err.number: description = phase & ": " & Err.description
    Resume CleanExit
End Sub

' Mémorise le français lorsque FR est demandé, sinon l'anglais, sans modifier les autres domaines du classeur.
Public Sub Constraints_SetLanguage(ByVal languageCode As String)
    Select Case UCase$(Trim$(languageCode))
        Case "FR"
            gConstraintsLanguage = "FR"
        Case Else
            gConstraintsLanguage = "EN"
    End Select
End Sub

' Retourne la langue mémorisée des contraintes ou l'initialise à partir du paramétrage propre à cette feuille.
Public Function Constraints_CurrentLanguage() As String
    If UCase$(Trim$(gConstraintsLanguage)) <> "FR" And _
       UCase$(Trim$(gConstraintsLanguage)) <> "EN" Then
        gConstraintsLanguage = Settings_GetOwnerLanguage("CONSTRAINTS")
    End If
    Constraints_CurrentLanguage = gConstraintsLanguage
End Function

' Affiche les avertissements de liste pour les types et l'activation, puis annule une saisie d'échéance non reconnue comme date. Ne lance pas le calcul planning.
Public Sub Handle_Constraints_Change(ByVal ws As Worksheet, ByVal Target As Range)

    Dim tbl As ListObject
    Dim rngDeadline As Range
    Dim rngToCheck As Range
    Dim cell As Range
    Dim cellValue As String
    Dim choices As Range
    Dim messages As Collection

    On Error GoTo SafeExit

    Set tbl = ws.ListObjects(CONSTRAINTS_TABLE_NAME)
    If tbl.DataBodyRange Is Nothing Then Exit Sub

    Set choices = Application.Union( _
        SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_START_CONSTRAINT_TYPE).DataBodyRange, _
        SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_FINISH_CONSTRAINT_TYPE).DataBodyRange, _
        SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_ACTIVE).DataBodyRange)
    Set choices = Application.Intersect(Target, choices)
    If Not choices Is Nothing Then
        Set messages = New Collection
        For Each cell In choices.cells
            ' Keep Excel's declarative list rule and the existing warning severity.
            If Not cell.validation.value Then
                CalcBridge_AddConsoleMessage messages, "WARNING", cell.validation.errorTitle & vbCrLf & cell.validation.errorMessage
            End If
        Next cell
        If messages.count > 0 Then CalcBridge_ShowPlanningConsole messages
    End If

    Set rngDeadline = SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_DEADLINE).DataBodyRange
    Set rngToCheck = Intersect(Target, rngDeadline)
    If rngToCheck Is Nothing Then Exit Sub

    For Each cell In rngToCheck
        cellValue = Trim$(CStr(cell.value))
        If cellValue <> "" Then
            If Not IsDate(cell.value) Then
                Application.EnableEvents = False
                Application.Undo

                CalcBridge_ShowSingleConsoleMessage "STOP", "COMMON.ERROR.INVALID_DEADLINE"
                GoTo SafeExit
            End If
        End If
    Next cell

SafeExit:
    Application.EnableEvents = True

End Sub

' Réaligne les lignes de contraintes sur les tâches identifiées de la WBS et actualise leurs informations de planning, en conservant les saisies de contraintes retrouvées par identifiant.
Public Sub Import_WBS_To_Constraints()

    Dim perfScope As clsPerfScope

    Dim wsWBS As Worksheet
    Dim wsConstraints As Worksheet
    Dim tblWBS As ListObject
    Dim tblConstraints As ListObject

    Dim mapWBS As Object
    Dim mapConstraints As Object
    Dim existingById As Object
    Dim summaryByWbs As Object

    Dim arrWBS As Variant
    Dim outArr() As Variant
    Dim rowCountWBS As Long
    Dim targetRows As Long
    Dim outRow As Long
    Dim r As Long
    Dim errorNumber As Long, errorSource As String, errorDescription As String

    Set perfScope = Profiler_BeginScope("Import_WBS_To_Constraints", "Excel Table Sync")

    On Error GoTo ErrHandler

    Set wsWBS = ThisWorkbook.Worksheets(WBS_SHEET_NAME)
    Set tblWBS = wsWBS.ListObjects(WBS_TABLE_NAME)

    Set wsConstraints = EnsureConstraintsWorksheet()
    Set tblConstraints = EnsureConstraintsTable(wsConstraints)

    Set mapWBS = CanonicalIdentity_BuildColumnMap(tblWBS)
    Set mapConstraints = CanonicalIdentity_BuildColumnMap(tblConstraints)

    RequireColumns_Constraints mapWBS, Array( _
        VTS_COL_ID, VTS_COL_WBS, VTS_COL_TASK_NAME, VTS_COL_TASK_DESCRIPTION, VTS_COL_TASK_TYPE, _
        VTS_COL_CALCULATED_START, VTS_COL_CALCULATED_FINISH, _
        VTS_COL_CALCULATED_DURATION, VTS_COL_DRIVING_LOGIC), "tbl_WBS"

    RequireColumns_Constraints mapConstraints, ConstraintsHeaders(), CONSTRAINTS_TABLE_NAME

    Set existingById = BuildExistingConstraintRows(tblConstraints, mapConstraints)

    If tblWBS.DataBodyRange Is Nothing Then
        rowCountWBS = 0
        Set summaryByWbs = CreateObject("Scripting.Dictionary")
    Else
        arrWBS = tblWBS.DataBodyRange.value
        rowCountWBS = UBound(arrWBS, 1)
        Set summaryByWbs = BuildSummaryWbsMap(arrWBS, mapWBS)
    End If

    If rowCountWBS > 0 Then
        targetRows = CountConstraintSourceRows(arrWBS, mapWBS)
    Else
        targetRows = 0
    End If
    ResizeTableToRowCount_Constraints tblConstraints, targetRows

    If targetRows = 0 Then
        ApplyConstraintsFormats tblConstraints
        GoTo SafeExit
    End If

    ReDim outArr(1 To targetRows, 1 To tblConstraints.ListColumns.count)

    outRow = 0

    If rowCountWBS > 0 Then
        For r = 1 To rowCountWBS
            If ConstraintSourceRowHasIdentity(arrWBS, r, mapWBS) Then
                outRow = outRow + 1
                FillConstraintOutputRowFromWBS outArr, outRow, arrWBS, r, mapWBS, mapConstraints, existingById, summaryByWbs
            End If
        Next r
    End If

    tblConstraints.DataBodyRange.value = outArr
    ApplyConstraintsFormats tblConstraints

SafeExit:
    Exit Sub

ErrHandler:
    ' The workflow owns presentation; capture before any formatter or cleanup.
    errorNumber = Err.number: errorSource = Err.source: errorDescription = Err.description
    Err.Raise errorNumber, errorSource, errorDescription

End Sub

' Ouvre une session d'événements pour une synchronisation autonome des contraintes et laisse le traitement commun présenter ses diagnostics.
Public Sub Sync_Constraints_To_CALC()

    BeginPlanningEventRun "Sync_Constraints_To_CALC"
    Sync_Constraints_To_CALC_Impl True

End Sub

' Réutilise la synchronisation commune dans une opération plus large en ajoutant les diagnostics à la collection de l'appelant, sans ouvrir de console intermédiaire.
Public Function Sync_Constraints_To_CALC_ForWorkflow( _
    ByVal consoleMessages As Collection) As Boolean

    Sync_Constraints_To_CALC_ForWorkflow = _
        Sync_Constraints_To_CALC_Impl(False, consoleMessages)

End Function

' Valide les saisies avant d'écrire les colonnes de contraintes CALC préparées en mémoire. Transmet les échéances indépendamment de l'activation et exclut les contraintes de dates des parents et tâches d'effort continu.
Private Function Sync_Constraints_To_CALC_Impl( _
    ByVal showConsole As Boolean, _
    Optional ByVal externalConsoleMessages As Collection) As Boolean

    Dim perfScope As clsPerfScope

    Dim wsCalc As Worksheet
    Dim wsConstraints As Worksheet
    Dim tblCalc As ListObject
    Dim tblConstraints As ListObject

    Dim mapCalc As Object
    Dim mapConstraints As Object
    Dim calcRowById As Object

    Dim arrCalc As Variant
    Dim arrConstraints As Variant

    Dim r As Long
    Dim calcRow As Long
    Dim idVal As String
    Dim activeVal As String
    Dim consoleMessages As Collection
    Dim syncFailed As Boolean

    Set perfScope = Profiler_BeginScope("Sync_Constraints_To_CALC_Impl", "Excel Table Sync")

    On Error GoTo ErrHandler

    If externalConsoleMessages Is Nothing Then
        Set consoleMessages = New Collection
    Else
        Set consoleMessages = externalConsoleMessages
    End If

    Ensure_Calc_Infrastructure consoleMessages

    Set wsCalc = ThisWorkbook.Worksheets("CALC")
    Set tblCalc = wsCalc.ListObjects("tbl_CALC")

    On Error Resume Next
    Set wsConstraints = ThisWorkbook.Worksheets(CONSTRAINTS_SHEET_NAME)
    If Not wsConstraints Is Nothing Then
        Set tblConstraints = wsConstraints.ListObjects(CONSTRAINTS_TABLE_NAME)
    End If
    On Error GoTo ErrHandler

    If tblConstraints Is Nothing Then
        Err.Raise vbObjectError + 8610, "Sync_Constraints_To_CALC", _
            PlanningMessageText_Format("CONSTRAINTS.ERROR.MISSING_TABLE", _
                TextCatalog_Arguments("Table", CONSTRAINTS_TABLE_NAME), _
                TextCatalog_Arguments("Table", CONSTRAINTS_TABLE_NAME))
    End If

    Set mapCalc = CanonicalIdentity_BuildColumnMap(tblCalc)
    Set mapConstraints = CanonicalIdentity_BuildColumnMap(tblConstraints)

    RequireColumns_Constraints mapCalc, CalcConstraintHeaders(), "tbl_CALC"
    RequireColumns_Constraints mapConstraints, Array( _
        VTS_COL_ID, _
        VTS_COL_WBS, _
        VTS_COL_TASK_NAME, _
        VTS_COL_TASK_TYPE, _
        VTS_COL_IS_SUMMARY, _
        VTS_COL_START_CONSTRAINT_TYPE, _
        VTS_COL_START_CONSTRAINT_DATE, _
        VTS_COL_FINISH_CONSTRAINT_TYPE, _
        VTS_COL_FINISH_CONSTRAINT_DATE, _
        VTS_COL_DEADLINE, _
        VTS_COL_ACTIVE), CONSTRAINTS_TABLE_NAME

    If tblCalc.DataBodyRange Is Nothing Then
        If Not tblConstraints.DataBodyRange Is Nothing Then
            If HasActiveConstraints(tblConstraints, mapConstraints) Then
                Err.Raise vbObjectError + 8611, "Sync_Constraints_To_CALC", _
                    PlanningMessageText_Format("CONSTRAINTS.ERROR.CALC_EMPTY")
            End If
        End If
        GoTo SafeExit
    End If

    arrCalc = tblCalc.DataBodyRange.value
    Set calcRowById = CanonicalIdentity_BuildCalcRowById(arrCalc, mapCalc)

    ClearCalcConstraintColumns arrCalc, mapCalc

    If Not tblConstraints.DataBodyRange Is Nothing Then
        arrConstraints = tblConstraints.DataBodyRange.value

        ValidateActiveConstraints arrConstraints, mapConstraints, calcRowById, consoleMessages

        For r = 1 To UBound(arrConstraints, 1)
            idVal = Trim$(CStr(arrConstraints(r, mapConstraints(VTS_COL_ID))))
            activeVal = NormalizeActiveValue(arrConstraints(r, mapConstraints(VTS_COL_ACTIVE)))

            If HasValue(arrConstraints(r, mapConstraints(VTS_COL_DEADLINE))) And _
                Not HasConstraintDate(arrConstraints(r, mapConstraints(VTS_COL_DEADLINE))) Then
                Err.Raise vbObjectError + 8614, "Sync_Constraints_To_CALC", _
                    PlanningMessageText_Format("CONSTRAINTS.ERROR.INVALID_DEADLINE_ID", _
                        TextCatalog_Arguments("Id", idVal), TextCatalog_Arguments("Id", idVal))
            End If

            If idVal <> "" Then
                If calcRowById.exists(idVal) Then
                    If HasConstraintDate(arrConstraints(r, mapConstraints(VTS_COL_DEADLINE))) Then
                        calcRow = CLng(calcRowById(idVal))
                        arrCalc(calcRow, mapCalc("Deadline")) = arrConstraints(r, mapConstraints(VTS_COL_DEADLINE))
                    End If
                End If
            End If

            If activeVal = "YES" Then
                If idVal = "" Then
                    Err.Raise vbObjectError + 8612, "Sync_Constraints_To_CALC", _
                        PlanningMessageText_Format("CONSTRAINTS.ERROR.ACTIVE_EMPTY_ID")
                End If

                If IsConstraintSummaryRow(arrConstraints(r, mapConstraints(VTS_COL_IS_SUMMARY))) Then GoTo NextConstraintRow
                If IsConstraintLevelOfEffort(arrConstraints(r, mapConstraints(VTS_COL_TASK_TYPE))) Then GoTo NextConstraintRow

                If Not calcRowById.exists(idVal) Then
                    Err.Raise vbObjectError + 8613, "Sync_Constraints_To_CALC", _
                        PlanningMessageText_Format("CONSTRAINTS.ERROR.ID_NOT_IN_CALC", _
                            TextCatalog_Arguments("Id", idVal), TextCatalog_Arguments("Id", idVal))
                End If

                If IsActiveConstraintEmpty(arrConstraints, r, mapConstraints) Then GoTo NextConstraintRow

                calcRow = CLng(calcRowById(idVal))

                arrCalc(calcRow, mapCalc("Constraint Active")) = "Yes"
                arrCalc(calcRow, mapCalc("Start Constraint Type")) = _
                    arrConstraints(r, mapConstraints(VTS_COL_START_CONSTRAINT_TYPE))
                arrCalc(calcRow, mapCalc("Start Constraint Date")) = _
                    arrConstraints(r, mapConstraints(VTS_COL_START_CONSTRAINT_DATE))
                arrCalc(calcRow, mapCalc("Finish Constraint Type")) = _
                    arrConstraints(r, mapConstraints(VTS_COL_FINISH_CONSTRAINT_TYPE))
                arrCalc(calcRow, mapCalc("Finish Constraint Date")) = _
                    arrConstraints(r, mapConstraints(VTS_COL_FINISH_CONSTRAINT_DATE))
            End If

NextConstraintRow:
        Next r
    End If

    WriteCalcConstraintColumns tblCalc, mapCalc, arrCalc
    ApplyCalcConstraintFormats tblCalc

SafeExit:
    Sync_Constraints_To_CALC_Impl = Not syncFailed

    If showConsole And Not consoleMessages Is Nothing Then
        If consoleMessages.count > 0 Then CalcBridge_ShowPlanningConsole consoleMessages
    End If
    Exit Function

ErrHandler:
    syncFailed = True
    If consoleMessages Is Nothing Then Set consoleMessages = New Collection

    If Err.source = "ValidateActiveConstraints" Then
        CalcBridge_AddConsoleMessage consoleMessages, "STOP", Err.description
    Else
        CalcBridge_AddConsoleMessage consoleMessages, "STOP", _
            PlanningMessageText_Format("CONSTRAINTS.SYNC.ERROR", _
                TextCatalog_Arguments("Details", Err.description), _
                TextCatalog_Arguments("Details", Err.description))
    End If

    Resume SafeExit

End Function

' Retrouve ou crée la feuille des contraintes et réactive la feuille de départ si une création a changé la sélection.
Private Function EnsureConstraintsWorksheet() As Worksheet

    Dim ws As Worksheet
    Dim wsStart As Worksheet

    Set wsStart = ActiveSheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(CONSTRAINTS_SHEET_NAME)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(after:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count))
        ws.name = CONSTRAINTS_SHEET_NAME
        If Not wsStart Is Nothing Then wsStart.Activate
    End If

    Set EnsureConstraintsWorksheet = ws

End Function

' Crée ou complète la table avec les colonnes du schéma courant, puis applique les formats et les aides de saisie.
Private Function EnsureConstraintsTable(ByVal ws As Worksheet) As ListObject

    Dim tbl As ListObject
    Dim headers As Variant
    Dim headerCount As Long
    Dim rng As Range
    Dim i As Long
    Dim lc As listColumn
    Dim headerName As String

    Constraints_SetLanguage Settings_GetOwnerLanguage("CONSTRAINTS")
    headers = ConstraintsHeaders()
    headerCount = UBound(headers) - LBound(headers) + 1

    On Error Resume Next
    Set tbl = ws.ListObjects(CONSTRAINTS_TABLE_NAME)
    On Error GoTo 0

    If tbl Is Nothing Then
        Set rng = ws.Range(CONSTRAINTS_TOP_LEFT).Resize(2, headerCount)
        rng.Clear

        For i = 0 To headerCount - 1
            rng.cells(1, i + 1).value = SchemaCurrentColumnTitle( _
                VTS_TABLE_CONSTRAINTS, CStr(headers(LBound(headers) + i)))
        Next i

        Set tbl = ws.ListObjects.Add(xlSrcRange, rng, , xlYes)
        tbl.name = CONSTRAINTS_TABLE_NAME
        tbl.Range.columns.AutoFit

        If Not tbl.DataBodyRange Is Nothing Then tbl.DataBodyRange.ClearContents
    Else
        For i = LBound(headers) To UBound(headers)
            headerName = SchemaCurrentColumnTitle(VTS_TABLE_CONSTRAINTS, CStr(headers(i)))
            Set lc = Nothing
            On Error Resume Next
            Set lc = tbl.ListColumns(headerName)
            On Error GoTo 0

            If lc Is Nothing Then
                Set lc = tbl.ListColumns.Add
                lc.name = headerName
            End If
        Next i
    End If

    ApplyConstraintsFormats tbl
    Constraints_Present tbl
    Set EnsureConstraintsTable = tbl

End Function

' Fournit les clés de colonnes de contraintes définies par le schéma commun, sans entretenir une liste locale distincte.
Private Function ConstraintsHeaders() As Variant

    ConstraintsHeaders = SchemaColumnKeys(VTS_TABLE_CONSTRAINTS)

End Function

' Énumère les colonnes CALC indispensables pour rapprocher une tâche de ses contraintes et de son échéance.
Private Function CalcConstraintHeaders() As Variant

    CalcConstraintHeaders = Array( _
        "ID", _
        "Constraint Active", _
        "Start Constraint Type", _
        "Start Constraint Date", _
        "Finish Constraint Type", _
        "Finish Constraint Date", _
        "Deadline")

End Function

' Interrompt la préparation lorsqu'une colonne requise manque et nomme la table ainsi que la colonne dans le message traduit.
Private Sub RequireColumns_Constraints( _
    ByVal mapCol As Object, _
    ByVal requiredCols As Variant, _
    ByVal tableName As String)

    Dim c As Variant

    For Each c In requiredCols
        If Not mapCol.exists(CStr(c)) Then
            Err.Raise vbObjectError + 8601, "RequireColumns_Constraints", _
                PlanningMessageText_Format("CONSTRAINTS.ERROR.MISSING_REQUIRED_COLUMN", _
                    TextCatalog_Arguments("Table", tableName, "Column", CStr(c)), _
                    TextCatalog_Arguments("Table", tableName, "Column", CStr(c)))
        End If
    Next c

End Sub

' Réinitialise en mémoire les contraintes et échéances de toutes les lignes CALC afin qu'une ancienne valeur ne survive pas à la nouvelle synchronisation.
Private Sub ClearCalcConstraintColumns( _
    ByRef arrCalc As Variant, _
    ByVal mapCalc As Object)

    Dim r As Long

    For r = 1 To UBound(arrCalc, 1)
        arrCalc(r, mapCalc("Constraint Active")) = "No"
        arrCalc(r, mapCalc("Start Constraint Type")) = Empty
        arrCalc(r, mapCalc("Start Constraint Date")) = Empty
        arrCalc(r, mapCalc("Finish Constraint Type")) = Empty
        arrCalc(r, mapCalc("Finish Constraint Date")) = Empty
        arrCalc(r, mapCalc("Deadline")) = Empty
    Next r

End Sub

' Contrôle l'identité, les types et les dates des contraintes actives. Journalise les contraintes ignorées sur parents et tâches d'effort continu et conserve les avertissements pour la console.
Private Sub ValidateActiveConstraints( _
    ByRef arrConstraints As Variant, _
    ByVal mapConstraints As Object, _
    ByVal calcRowById As Object, _
    ByVal consoleMessages As Collection)

    Dim r As Long
    Dim idVal As String
    Dim startType As String
    Dim finishType As String
    Dim eventHashVal As String
    Dim eventReceipt As Object

    For r = 1 To UBound(arrConstraints, 1)
        If NormalizeActiveValue(arrConstraints(r, mapConstraints(VTS_COL_ACTIVE))) <> "YES" Then GoTo NextRow

        idVal = Trim$(CStr(arrConstraints(r, mapConstraints(VTS_COL_ID))))
        startType = Trim$(CStr(arrConstraints(r, mapConstraints(VTS_COL_START_CONSTRAINT_TYPE))))
        finishType = Trim$(CStr(arrConstraints(r, mapConstraints(VTS_COL_FINISH_CONSTRAINT_TYPE))))

        If idVal = "" Then
            Err.Raise vbObjectError + 8620, "ValidateActiveConstraints", _
                PlanningMessageText_Format("CONSTRAINTS.ERROR.ACTIVE_EMPTY_ID")
        End If

        If IsConstraintSummaryRow(arrConstraints(r, mapConstraints(VTS_COL_IS_SUMMARY))) Then
            eventHashVal = BuildPlanningEventIdentityV2( _
                "WARNING", "CONSTRAINT_PARENT_IGNORED", "TASK", _
                Trim$(CStr(arrConstraints(r, mapConstraints(VTS_COL_ID)))))

            Set eventReceipt = LogPlanningEvent( _
                "WARNING", _
                "CONSTRAINT_PARENT_IGNORED", _
                eventHashVal, _
                TextCatalog_Get("CONSTRAINTS.DIAG.PARENT_IGNORED", TEXT_LANGUAGE_FR), _
                TextCatalog_Get("CONSTRAINTS.DIAG.PARENT_IGNORED", TEXT_LANGUAGE_EN), _
                TextCatalog_Get("CONSTRAINTS.DIAG.PARENT_IGNORED.DETAIL", TEXT_LANGUAGE_FR), _
                TextCatalog_Get("CONSTRAINTS.DIAG.PARENT_IGNORED.DETAIL", TEXT_LANGUAGE_EN), _
                "ValidateActiveConstraints", _
                "CONSTRAINTS", _
                "tbl_CONSTRAINTS", _
                Trim$(CStr(arrConstraints(r, mapConstraints(VTS_COL_ID)))), _
                Trim$(CStr(arrConstraints(r, mapConstraints(VTS_COL_WBS)))), _
                Trim$(CStr(arrConstraints(r, mapConstraints(VTS_COL_TASK_NAME)))))

            AddConstraintWarning consoleMessages, _
                BuildConstraintValidationMessage( _
                    arrConstraints, r, mapConstraints, _
                    "CONSTRAINTS.DIAG.PARENT_IGNORED", _
                    "CONSTRAINTS.DIAG.PARENT_IGNORED.DETAIL"), _
                True, _
                "CONSTRAINT_PARENT_IGNORED", _
                eventHashVal, _
                eventReceipt
            GoTo NextRow
        End If

        If IsConstraintLevelOfEffort(arrConstraints(r, mapConstraints(VTS_COL_TASK_TYPE))) Then
            eventHashVal = BuildPlanningEventIdentityV2( _
                "WARNING", "CONSTRAINT_LOE_IGNORED", "TASK", _
                Trim$(CStr(arrConstraints(r, mapConstraints(VTS_COL_ID)))))

            Set eventReceipt = LogPlanningEvent( _
                "WARNING", _
                "CONSTRAINT_LOE_IGNORED", _
                eventHashVal, _
                TextCatalog_Get("CONSTRAINTS.DIAG.LOE_IGNORED", TEXT_LANGUAGE_FR), _
                TextCatalog_Get("CONSTRAINTS.DIAG.LOE_IGNORED", TEXT_LANGUAGE_EN), _
                TextCatalog_Get("CONSTRAINTS.DIAG.LOE_IGNORED.DETAIL", TEXT_LANGUAGE_FR), _
                TextCatalog_Get("CONSTRAINTS.DIAG.LOE_IGNORED.DETAIL", TEXT_LANGUAGE_EN), _
                "ValidateActiveConstraints", _
                "CONSTRAINTS", _
                "tbl_CONSTRAINTS", _
                Trim$(CStr(arrConstraints(r, mapConstraints(VTS_COL_ID)))), _
                Trim$(CStr(arrConstraints(r, mapConstraints(VTS_COL_WBS)))), _
                Trim$(CStr(arrConstraints(r, mapConstraints(VTS_COL_TASK_NAME)))))

            AddConstraintWarning consoleMessages, _
                BuildConstraintValidationMessage( _
                    arrConstraints, r, mapConstraints, _
                    "CONSTRAINTS.DIAG.LOE_IGNORED", _
                    "CONSTRAINTS.DIAG.LOE_IGNORED.DETAIL"), _
                True, _
                "CONSTRAINT_LOE_IGNORED", _
                eventHashVal, _
                eventReceipt
            GoTo NextRow
        End If

        If HasValue(arrConstraints(r, mapConstraints(VTS_COL_DEADLINE))) And _
            Not HasConstraintDate(arrConstraints(r, mapConstraints(VTS_COL_DEADLINE))) Then
            Err.Raise vbObjectError + 8630, "ValidateActiveConstraints", _
                BuildConstraintValidationMessage( _
                    arrConstraints, r, mapConstraints, _
                    "CONSTRAINTS.DIAG.INVALID_DEADLINE")
        End If
        If Not calcRowById.exists(idVal) Then
            Err.Raise vbObjectError + 8621, "ValidateActiveConstraints", _
                BuildConstraintValidationMessage( _
                    arrConstraints, r, mapConstraints, _
                    "CONSTRAINTS.DIAG.ID_NOT_IN_CALC")
        End If

        If startType <> "" And _
            startType <> "Start No Earlier Than" And _
            startType <> "Start No Later Than" And _
            startType <> "Must Start On" Then
            Err.Raise vbObjectError + 8624, "ValidateActiveConstraints", _
                BuildConstraintValidationMessage( _
                    arrConstraints, r, mapConstraints, _
                    "CONSTRAINTS.DIAG.UNKNOWN_START_TYPE")
        End If

        If finishType <> "" And _
            finishType <> "Finish No Earlier Than" And _
            finishType <> "Finish No Later Than" And _
            finishType <> "Must Finish On" Then
            Err.Raise vbObjectError + 8625, "ValidateActiveConstraints", _
                BuildConstraintValidationMessage( _
                    arrConstraints, r, mapConstraints, _
                    "CONSTRAINTS.DIAG.UNKNOWN_FINISH_TYPE")
        End If

        If startType <> "" And Not HasConstraintDate(arrConstraints(r, mapConstraints(VTS_COL_START_CONSTRAINT_DATE))) Then
            Err.Raise vbObjectError + 8626, "ValidateActiveConstraints", _
                BuildConstraintValidationMessage( _
                    arrConstraints, r, mapConstraints, _
                    "CONSTRAINTS.DIAG.START_TYPE_WITHOUT_DATE")
        End If

        If HasConstraintDate(arrConstraints(r, mapConstraints(VTS_COL_START_CONSTRAINT_DATE))) And startType = "" Then
            Err.Raise vbObjectError + 8627, "ValidateActiveConstraints", _
                BuildConstraintValidationMessage( _
                    arrConstraints, r, mapConstraints, _
                    "CONSTRAINTS.DIAG.START_DATE_WITHOUT_TYPE")
        End If

        If finishType <> "" And Not HasConstraintDate(arrConstraints(r, mapConstraints(VTS_COL_FINISH_CONSTRAINT_DATE))) Then
            Err.Raise vbObjectError + 8628, "ValidateActiveConstraints", _
                BuildConstraintValidationMessage( _
                    arrConstraints, r, mapConstraints, _
                    "CONSTRAINTS.DIAG.FINISH_TYPE_WITHOUT_DATE")
        End If

        If HasConstraintDate(arrConstraints(r, mapConstraints(VTS_COL_FINISH_CONSTRAINT_DATE))) And finishType = "" Then
            Err.Raise vbObjectError + 8629, "ValidateActiveConstraints", _
                BuildConstraintValidationMessage( _
                    arrConstraints, r, mapConstraints, _
                    "CONSTRAINTS.DIAG.FINISH_DATE_WITHOUT_TYPE")
        End If

        If IsActiveConstraintEmpty(arrConstraints, r, mapConstraints) Then
            AddConstraintWarning consoleMessages, _
                BuildConstraintValidationMessage( _
                    arrConstraints, r, mapConstraints, _
                    "CONSTRAINTS.DIAG.EMPTY_IGNORED", _
                    "CONSTRAINTS.DIAG.EMPTY_IGNORED.DETAIL")
        End If

NextRow:
    Next r

End Sub

' Reconnaît une ligne sans type ni date de contrainte de début ou de fin ; la présence d'une échéance ne change pas ce résultat.
Private Function IsActiveConstraintEmpty( _
    ByRef arrConstraints As Variant, _
    ByVal rowIdx As Long, _
    ByVal mapConstraints As Object) As Boolean

    IsActiveConstraintEmpty = _
        Trim$(CStr(arrConstraints(rowIdx, mapConstraints(VTS_COL_START_CONSTRAINT_TYPE)))) = "" And _
        Not HasConstraintDate(arrConstraints(rowIdx, mapConstraints(VTS_COL_START_CONSTRAINT_DATE))) And _
        Trim$(CStr(arrConstraints(rowIdx, mapConstraints(VTS_COL_FINISH_CONSTRAINT_TYPE)))) = "" And _
        Not HasConstraintDate(arrConstraints(rowIdx, mapConstraints(VTS_COL_FINISH_CONSTRAINT_DATE)))

End Function

' Accepte comme date de contrainte une valeur non vide reconnue comme date ou nombre, y compris un numéro de série Excel.
Private Function HasConstraintDate(ByVal value As Variant) As Boolean

    If IsEmpty(value) Then Exit Function
    If IsNull(value) Then Exit Function
    If Trim$(CStr(value)) = "" Then Exit Function

    If IsDate(value) Or IsNumeric(value) Then
        HasConstraintDate = True
    End If

End Function

' Reconnaît les indicateurs textuels ou numériques utilisés pour marquer une tâche de synthèse.
Private Function IsConstraintSummaryRow(ByVal value As Variant) As Boolean

    Dim txt As String

    If IsEmpty(value) Or IsNull(value) Then Exit Function

    txt = LCase$(Trim$(CStr(value)))
    IsConstraintSummaryRow = (txt = "true" Or txt = "yes" Or txt = "1" Or txt = "summary")

End Function

' Identifie une tâche d'effort continu à partir de son type canonique afin d'écarter ses contraintes de dates.
Private Function IsConstraintLevelOfEffort(ByVal value As Variant) As Boolean

    IsConstraintLevelOfEffort = (LCase$(Trim$(CStr(value))) = "level of effort")

End Function

' Recherche au moins une ligne activée avec un type ou une date de contrainte, pour détecter des contraintes impossibles à appliquer lorsque CALC est vide.
Private Function HasActiveConstraints( _
    ByVal tblConstraints As ListObject, _
    ByVal mapConstraints As Object) As Boolean

    Dim arrConstraints As Variant
    Dim r As Long

    If tblConstraints.DataBodyRange Is Nothing Then Exit Function

    arrConstraints = tblConstraints.DataBodyRange.value

    For r = 1 To UBound(arrConstraints, 1)
        If NormalizeActiveValue(arrConstraints(r, mapConstraints(VTS_COL_ACTIVE))) = "YES" Then
            If IsActiveConstraintEmpty(arrConstraints, r, mapConstraints) Then GoTo NextRow

            HasActiveConstraints = True
            Exit Function
        End If

NextRow:
    Next r

End Function

' Ramène les réponses affirmatives admises, dont Oui, vrai et 1, à YES ; toute autre valeur devient NO.
Private Function NormalizeActiveValue(ByVal rawValue As Variant) As String

    Dim s As String

    s = UCase$(Trim$(CStr(rawValue)))

    Select Case s
        Case "YES", "Y", "TRUE", "1", "OUI"
            NormalizeActiveValue = "YES"
        Case Else
            NormalizeActiveValue = "NO"
    End Select

End Function

' Présente les types et l'activation en texte et les dates de contraintes et d'échéance au format jour/mois/année dans CALC.
Private Sub ApplyCalcConstraintFormats(ByVal tblCalc As ListObject)

    On Error Resume Next

    tblCalc.ListColumns("Constraint Active").DataBodyRange.numberFormat = "@"
    tblCalc.ListColumns("Start Constraint Type").DataBodyRange.numberFormat = "@"
    tblCalc.ListColumns("Start Constraint Date").DataBodyRange.numberFormat = "dd/mm/yyyy"
    tblCalc.ListColumns("Finish Constraint Type").DataBodyRange.numberFormat = "@"
    tblCalc.ListColumns("Finish Constraint Date").DataBodyRange.numberFormat = "dd/mm/yyyy"

        tblCalc.ListColumns("Deadline").DataBodyRange.numberFormat = "dd/mm/yyyy"

    On Error GoTo 0

End Sub

' Écrit les six colonnes de contraintes et d'échéance depuis les tableaux préparés, sans remplacer les autres colonnes CALC.
Private Sub WriteCalcConstraintColumns( _
    ByVal tblCalc As ListObject, _
    ByVal mapCalc As Object, _
    ByRef arrCalc As Variant)

    tblCalc.ListColumns("Constraint Active").DataBodyRange.value = _
        GetConstraintColumnArray(arrCalc, mapCalc("Constraint Active"))
    tblCalc.ListColumns("Start Constraint Type").DataBodyRange.value = _
        GetConstraintColumnArray(arrCalc, mapCalc("Start Constraint Type"))
    tblCalc.ListColumns("Start Constraint Date").DataBodyRange.value = _
        GetConstraintColumnArray(arrCalc, mapCalc("Start Constraint Date"))
    tblCalc.ListColumns("Finish Constraint Type").DataBodyRange.value = _
        GetConstraintColumnArray(arrCalc, mapCalc("Finish Constraint Type"))
    tblCalc.ListColumns("Finish Constraint Date").DataBodyRange.value = _
        GetConstraintColumnArray(arrCalc, mapCalc("Finish Constraint Date"))

    tblCalc.ListColumns("Deadline").DataBodyRange.value = _
        GetConstraintColumnArray(arrCalc, mapCalc("Deadline"))

End Sub

' Extrait une colonne du tableau de travail sous une forme directement inscriptible dans une colonne Excel.
Private Function GetConstraintColumnArray( _
    ByRef sourceArr As Variant, _
    ByVal colIndex As Long) As Variant

    Dim result() As Variant
    Dim r As Long

    ReDim result(1 To UBound(sourceArr, 1), 1 To 1)

    For r = 1 To UBound(sourceArr, 1)
        result(r, 1) = sourceArr(r, colIndex)
    Next r

    GetConstraintColumnArray = result

End Function

' Mémorise la première ligne de contraintes de chaque identifiant afin de préserver ses saisies pendant le réalignement avec la WBS.
Private Function BuildExistingConstraintRows( _
    ByVal tbl As ListObject, _
    ByVal mapConstraints As Object) As Object

    Dim perfScope As clsPerfScope

    Dim d As Object
    Dim rowData As Object
    Dim arr As Variant
    Dim r As Long
    Dim c As Variant
    Dim idVal As String
    Dim headers As Variant

    Set perfScope = Profiler_BeginScope("BuildExistingConstraintRows", "Dictionary")

    Set d = CreateObject("Scripting.Dictionary")
    headers = ConstraintsHeaders()

    If tbl.DataBodyRange Is Nothing Then
        Set BuildExistingConstraintRows = d
        Exit Function
    End If

    arr = tbl.DataBodyRange.value

    For r = 1 To UBound(arr, 1)
        idVal = Trim$(CStr(arr(r, mapConstraints(VTS_COL_ID))))

        If idVal <> "" Then
            If Not d.exists(idVal) Then
                Set rowData = CreateObject("Scripting.Dictionary")

                For Each c In headers
                    If mapConstraints.exists(CStr(c)) Then
                        rowData(CStr(c)) = arr(r, mapConstraints(CStr(c)))
                    Else
                        rowData(CStr(c)) = Empty
                    End If
                Next c

                d.Add idVal, rowData
            End If
        End If
    Next r

    Set BuildExistingConstraintRows = d

End Function

' Compte les lignes WBS portant une identité pour dimensionner la future table de contraintes sans ajouter de lignes de saisie vides.
Private Function CountConstraintSourceRows( _
    ByRef arrWBS As Variant, _
    ByVal mapWBS As Object) As Long

    Dim r As Long

    For r = 1 To UBound(arrWBS, 1)
        If ConstraintSourceRowHasIdentity(arrWBS, r, mapWBS) Then
            CountConstraintSourceRows = CountConstraintSourceRows + 1
        End If
    Next r

End Function

' Retient une ligne WBS dès qu'un identifiant ou un code WBS normalisé est présent.
Private Function ConstraintSourceRowHasIdentity( _
    ByRef arrWBS As Variant, _
    ByVal rowIndex As Long, _
    ByVal mapWBS As Object) As Boolean

    Dim idVal As String
    Dim wbsVal As String

    If mapWBS Is Nothing Then Exit Function

    If mapWBS.exists(VTS_COL_ID) Then idVal = Trim$(CStr(arrWBS(rowIndex, mapWBS(VTS_COL_ID))))
    If mapWBS.exists(VTS_COL_WBS) Then wbsVal = NormalizeWBS(CStr(arrWBS(rowIndex, mapWBS(VTS_COL_WBS))))

    ConstraintSourceRowHasIdentity = (idVal <> "" Or wbsVal <> "")

End Function

' Recense les codes WBS parents directs rencontrés dans la WBS pour renseigner l'indicateur de synthèse des contraintes.
Private Function BuildSummaryWbsMap( _
    ByRef arrWBS As Variant, _
    ByVal mapWBS As Object) As Object

    Dim d As Object
    Dim r As Long
    Dim wbsVal As String
    Dim parentWbs As String

    Set d = CreateObject("Scripting.Dictionary")

    For r = 1 To UBound(arrWBS, 1)
        wbsVal = NormalizeWBS(CStr(arrWBS(r, mapWBS(VTS_COL_WBS))))
        parentWbs = GetParentWBS(wbsVal)

        If parentWbs <> "" Then d(parentWbs) = True
    Next r

    Set BuildSummaryWbsMap = d

End Function

' Prépare une ligne avec l'identité et les résultats actuels de la WBS, puis récupère les contraintes et commentaires déjà saisis pour cette tâche.
Private Sub FillConstraintOutputRowFromWBS( _
    ByRef outArr() As Variant, _
    ByVal outRow As Long, _
    ByRef arrWBS As Variant, _
    ByVal wbsRow As Long, _
    ByVal mapWBS As Object, _
    ByVal mapConstraints As Object, _
    ByVal existingById As Object, _
    ByVal summaryByWbs As Object)

    Dim idVal As String
    Dim wbsVal As String
    Dim existingRow As Object

    idVal = Trim$(CStr(arrWBS(wbsRow, mapWBS(VTS_COL_ID))))
    wbsVal = NormalizeWBS(CStr(arrWBS(wbsRow, mapWBS(VTS_COL_WBS))))

    If existingById.exists(idVal) Then
        Set existingRow = existingById(idVal)
    Else
        Set existingRow = Nothing
    End If

    outArr(outRow, mapConstraints(VTS_COL_ID)) = idVal
    outArr(outRow, mapConstraints(VTS_COL_WBS)) = wbsVal
    outArr(outRow, mapConstraints(VTS_COL_TASK_NAME)) = arrWBS(wbsRow, mapWBS(VTS_COL_TASK_NAME))
    outArr(outRow, mapConstraints(VTS_COL_TASK_DESCRIPTION)) = arrWBS(wbsRow, mapWBS(VTS_COL_TASK_DESCRIPTION))
    outArr(outRow, mapConstraints(VTS_COL_TASK_TYPE)) = arrWBS(wbsRow, mapWBS(VTS_COL_TASK_TYPE))
    outArr(outRow, mapConstraints(VTS_COL_IS_SUMMARY)) = IIf(summaryByWbs.exists(wbsVal), "TRUE", "FALSE")
    outArr(outRow, mapConstraints(VTS_COL_CALCULATED_START)) = arrWBS(wbsRow, mapWBS(VTS_COL_CALCULATED_START))
    outArr(outRow, mapConstraints(VTS_COL_CALCULATED_FINISH)) = arrWBS(wbsRow, mapWBS(VTS_COL_CALCULATED_FINISH))
    outArr(outRow, mapConstraints(VTS_COL_CALCULATED_DURATION)) = arrWBS(wbsRow, mapWBS(VTS_COL_CALCULATED_DURATION))
    outArr(outRow, mapConstraints(VTS_COL_DRIVING_LOGIC)) = arrWBS(wbsRow, mapWBS(VTS_COL_DRIVING_LOGIC))

    CopyPreservedConstraintFields outArr, outRow, mapConstraints, existingRow

End Sub

' Recopie les champs disponibles d'une ancienne ligne en laissant de côté les dates, la durée et la logique calculées, qui doivent provenir du planning courant.
Private Sub FillConstraintOutputRowFromExisting( _
    ByRef outArr() As Variant, _
    ByVal outRow As Long, _
    ByVal mapConstraints As Object, _
    ByVal existingRow As Object)

    Dim c As Variant

    For Each c In ConstraintsHeaders()
        If mapConstraints.exists(CStr(c)) Then
            If Not existingRow Is Nothing Then
                If existingRow.exists(CStr(c)) Then
                    If Not IsPlanningMirrorField(CStr(c)) Then
                        outArr(outRow, mapConstraints(CStr(c))) = existingRow(CStr(c))
                    End If
                End If
            End If
        End If
    Next c

End Sub

' Identifie les résultats de planning qui ne doivent pas être rétablis depuis une ancienne ligne de contraintes.
Private Function IsPlanningMirrorField(ByVal fieldName As String) As Boolean

    Select Case fieldName
        Case VTS_COL_CALCULATED_START, _
             VTS_COL_CALCULATED_FINISH, _
             VTS_COL_CALCULATED_DURATION, _
             VTS_COL_DRIVING_LOGIC
            IsPlanningMirrorField = True
    End Select

End Function

' Conserve les types, dates, échéance, activation et commentaire d'une tâche existante. Initialise les nouvelles tâches sans contrainte et avec activation à No.
Private Sub CopyPreservedConstraintFields( _
    ByRef outArr() As Variant, _
    ByVal outRow As Long, _
    ByVal mapConstraints As Object, _
    ByVal existingRow As Object)

    Dim fields As Variant
    Dim f As Variant

    fields = Array( _
        VTS_COL_START_CONSTRAINT_TYPE, _
        VTS_COL_START_CONSTRAINT_DATE, _
        VTS_COL_FINISH_CONSTRAINT_TYPE, _
        VTS_COL_FINISH_CONSTRAINT_DATE, _
        VTS_COL_DEADLINE, _
        VTS_COL_ACTIVE, _
        VTS_COL_COMMENT)

    For Each f In fields
        If mapConstraints.exists(CStr(f)) Then
            If existingRow Is Nothing Then
                If CStr(f) = VTS_COL_ACTIVE Then
                    outArr(outRow, mapConstraints(CStr(f))) = "No"
                Else
                    outArr(outRow, mapConstraints(CStr(f))) = Empty
                End If
            ElseIf existingRow.exists(CStr(f)) Then
                outArr(outRow, mapConstraints(CStr(f))) = existingRow(CStr(f))
            End If
        End If
    Next f

End Sub

' Ajoute ou supprime les lignes nécessaires pour atteindre le nombre exact de tâches, y compris une table physiquement vide.
Private Sub ResizeTableToRowCount_Constraints( _
    ByVal tbl As ListObject, _
    ByVal targetRows As Long)

    Dim perfScope As clsPerfScope

    Dim currentRows As Long
    Dim r As Long

    Set perfScope = Profiler_BeginScope("ResizeTableToRowCount_Constraints", "Excel Table Resize")

    If tbl.DataBodyRange Is Nothing Then
        currentRows = 0
    Else
        currentRows = tbl.ListRows.count
    End If

    If targetRows = 0 Then
        Do While tbl.ListRows.count > 0
            tbl.ListRows(tbl.ListRows.count).Delete
        Loop
        Exit Sub
    End If

    If currentRows < targetRows Then
        For r = currentRows + 1 To targetRows
            tbl.ListRows.Add
        Next r
    ElseIf currentRows > targetRows Then
        For r = currentRows To targetRows + 1 Step -1
            tbl.ListRows(r).Delete
        Next r
    End If

End Sub

' Applique aux colonnes de contraintes les formats du schéma et le format de date choisi, puis réinstalle les validations de saisie.
Private Sub ApplyConstraintsFormats(ByVal tbl As ListObject)

    Dim dateFormat As String

    On Error Resume Next

    dateFormat = Settings_GetDateNumberFormat()

    SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_ID).Range.numberFormat = "0"
    SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_WBS).Range.numberFormat = "@"
    SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_TASK_NAME).Range.numberFormat = "@"
    SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_TASK_DESCRIPTION).Range.numberFormat = "@"
    SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_TASK_TYPE).Range.numberFormat = "@"
    SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_IS_SUMMARY).Range.numberFormat = "@"
    SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_CALCULATED_START).Range.numberFormat = dateFormat
    SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_CALCULATED_FINISH).Range.numberFormat = dateFormat
    SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_CALCULATED_DURATION).Range.numberFormat = "0"
    SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_DRIVING_LOGIC).Range.numberFormat = "@"

    SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_START_CONSTRAINT_TYPE).Range.numberFormat = "@"
    SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_START_CONSTRAINT_DATE).Range.numberFormat = dateFormat
    SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_FINISH_CONSTRAINT_TYPE).Range.numberFormat = "@"
    SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_FINISH_CONSTRAINT_DATE).Range.numberFormat = dateFormat
    SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_DEADLINE).Range.numberFormat = dateFormat
SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_ACTIVE).Range.numberFormat = "@"
    SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_COMMENT).Range.numberFormat = "@"

    ApplyConstraintsValidation tbl

    On Error GoTo 0

End Sub

' Installe les choix traduits de contraintes de début, de fin et d'activation, avec aides de saisie mais sans affichage automatique des erreurs de liste par Excel.
Private Sub ApplyConstraintsValidation(ByVal tbl As ListObject)

    If tbl.DataBodyRange Is Nothing Then Exit Sub

    With SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_START_CONSTRAINT_TYPE).DataBodyRange.validation
        .Delete
        .Add Type:=xlValidateList, _
             AlertStyle:=xlValidAlertWarning, _
             Operator:=xlBetween, _
             Formula1:=TextCatalog_Get("CONSTRAINTS.VALIDATION.START_TYPE.LIST", Constraints_CurrentLanguage())
        .IgnoreBlank = True
        .InCellDropdown = True
        .inputTitle = TextCatalog_Get("CONSTRAINTS.VALIDATION.START_TYPE.INPUT_TITLE", Constraints_CurrentLanguage())
        .inputMessage = TextCatalog_Get("CONSTRAINTS.VALIDATION.START_TYPE.INPUT", Constraints_CurrentLanguage())
        .errorTitle = TextCatalog_Get("CONSTRAINTS.VALIDATION.START_TYPE.ERROR_TITLE", Constraints_CurrentLanguage())
        .errorMessage = TextCatalog_Get("CONSTRAINTS.VALIDATION.START_TYPE.ERROR", Constraints_CurrentLanguage())
        .ShowInput = True
        .ShowError = False
    End With

    With SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_FINISH_CONSTRAINT_TYPE).DataBodyRange.validation
        .Delete
        .Add Type:=xlValidateList, _
             AlertStyle:=xlValidAlertWarning, _
             Operator:=xlBetween, _
             Formula1:=TextCatalog_Get("CONSTRAINTS.VALIDATION.FINISH_TYPE.LIST", Constraints_CurrentLanguage())
        .IgnoreBlank = True
        .InCellDropdown = True
        .inputTitle = TextCatalog_Get("CONSTRAINTS.VALIDATION.FINISH_TYPE.INPUT_TITLE", Constraints_CurrentLanguage())
        .inputMessage = TextCatalog_Get("CONSTRAINTS.VALIDATION.FINISH_TYPE.INPUT", Constraints_CurrentLanguage())
        .errorTitle = TextCatalog_Get("CONSTRAINTS.VALIDATION.FINISH_TYPE.ERROR_TITLE", Constraints_CurrentLanguage())
        .errorMessage = TextCatalog_Get("CONSTRAINTS.VALIDATION.FINISH_TYPE.ERROR", Constraints_CurrentLanguage())
        .ShowInput = True
        .ShowError = False
    End With

    With SchemaListColumn(tbl, VTS_TABLE_CONSTRAINTS, VTS_COL_ACTIVE).DataBodyRange.validation
        .Delete
        .Add Type:=xlValidateList, _
             AlertStyle:=xlValidAlertWarning, _
             Operator:=xlBetween, _
             Formula1:=TextCatalog_Get("CONSTRAINTS.VALIDATION.ACTIVE.LIST", Constraints_CurrentLanguage())
        .IgnoreBlank = True
        .InCellDropdown = True
        .inputTitle = TextCatalog_Get("CONSTRAINTS.VALIDATION.ACTIVE.INPUT_TITLE", Constraints_CurrentLanguage())
        .inputMessage = TextCatalog_Get("CONSTRAINTS.VALIDATION.ACTIVE.INPUT", Constraints_CurrentLanguage())
        .errorTitle = TextCatalog_Get("CONSTRAINTS.VALIDATION.ACTIVE.ERROR_TITLE", Constraints_CurrentLanguage())
        .errorMessage = TextCatalog_Get("CONSTRAINTS.VALIDATION.ACTIVE.ERROR", Constraints_CurrentLanguage())
        .ShowInput = True
        .ShowError = False
    End With

End Sub

' Met à No les valeurs de la colonne d'activation reconnue, sans effacer les contraintes ni les échéances conservées dans la table.
Public Sub Constraints_DeactivateAll()

    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim activeCol As listColumn
    Dim col As listColumn
    Dim normalizedName As String

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(CONSTRAINTS_SHEET_NAME)
    If Not ws Is Nothing Then Set tbl = ws.ListObjects(CONSTRAINTS_TABLE_NAME)
    On Error GoTo 0

    If tbl Is Nothing Then Exit Sub
    If tbl.DataBodyRange Is Nothing Then Exit Sub

    For Each col In tbl.ListColumns
        normalizedName = UCase$(Trim$(CStr(col.name)))
        Select Case normalizedName
            Case "CONSTRAINT ACTIVE", "ACTIVE", "IS ACTIVE"
                Set activeCol = col
                Exit For
        End Select
    Next col

    If activeCol Is Nothing Then Exit Sub
    If activeCol.DataBodyRange Is Nothing Then Exit Sub

    activeCol.DataBodyRange.value = "No"

End Sub


