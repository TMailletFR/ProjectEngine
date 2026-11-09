Attribute VB_Name = "mod_GanttScenarioForkService"
Option Explicit

' Nom et mission : mod_GanttScenarioForkService transforme le scénario courant en nouveau fichier de planning autonome.
' Responsabilité : crée la copie, applique les valeurs de scénario à sa référence WBS, nettoie les états temporaires et exige une mise à jour forcée réussie avant sauvegarde.
' Entrées : classeur source déjà enregistré, valeurs de scénario par ID, schéma WBS, confirmation et préférences de dates.
' Sorties : copie horodatée ouverte et initialisée ; dates de référence et avancement transférés pour les tâches admissibles.
' Interactions : délègue les valeurs de scénario au service de simulation, les droits de modification WBS à la garde dédiée, puis utilise contraintes, historique et commande de mise à jour existants.
' Limites : ne possède pas de moteur distinct ; ne nettoie après échec que la copie réservée par cette opération et signale tout reliquat impossible à supprimer.


'===============================================================================
' DOMAINE / DOMAIN : Gantt
'
' FR
' Possede le workflow specialise indique par son nom et expose ses contrats stables.
' Ne possede pas les domaines appeles en dependance.
'
' EN
' Owns the named specialized workflow and exposes its stable contracts.
' Does not own the domains it calls as dependencies.
'
' CONTRATS / CONTRACTS : CreateScenarioPlanningFromCurrentScenario, InitializeScenarioPlanningCopyFromCurrentWorkbook
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : InitializeScenarioPlanningCopyFromCurrentWorkbook
'===============================================================================

Private Const WBS_SHEET As String = "WBS"
Private Const WBS_TABLE As String = "tbl_WBS"

' Après confirmation, enregistre une copie sans écraser le source, l'ouvre et y appelle l'initialisation de planning ; un échec est présenté par la console commune.
Public Sub CreateScenarioPlanningFromCurrentScenario()

    Dim answer As VbMsgBoxResult
    Dim newPath As String
    Dim newWb As Workbook
    Dim oldScreenUpdating As Boolean
    Dim oldAlerts As Boolean
    Dim oldEvents As Boolean
    Dim macroName As String
    Dim errorDescription As String
    Dim errorNumber As Long, errorSource As String
    Dim copyCreated As Boolean, reservation As Object, cleanupDescription As String
    Dim initialization As Variant

    answer = MsgBox( _
        TextCatalog_Get("GANTT.SCENARIO.CREATE.CONFIRMATION", Gantt_CurrentLanguage()), _
        vbQuestion + vbYesNo, _
        TextCatalog_Get(TXT_GANTT_SCENARIO_CREATE_TITLE, Gantt_CurrentLanguage()))

    If answer <> vbYes Then Exit Sub

    If Trim$(ThisWorkbook.Path) = "" Then
        CalcBridge_ShowSingleConsoleMessage "WARNING", "GANTT.SCENARIO.CREATE.UNSAVED"
        Exit Sub
    End If

    oldScreenUpdating = Application.ScreenUpdating
    oldAlerts = Application.DisplayAlerts
    oldEvents = Application.EnableEvents

    On Error GoTo Fail

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False

    newPath = BuildScenarioPlanningCopyPath()
    ' La réservation exclusive interdit d'écraser ou nettoyer un fichier préexistant.
    Set reservation = CreateObject("Scripting.FileSystemObject").CreateTextFile(newPath, False)
    copyCreated = True
    reservation.Close
    Set reservation = Nothing
    ThisWorkbook.SaveCopyAs newPath

    Set newWb = Application.Workbooks.Open(newPath, UpdateLinks:=0, ReadOnly:=False)
    If StrComp(newWb.FullName, newPath, vbTextCompare) <> 0 Then Err.Raise 5, , "Scenario workbook identity mismatch"
    Application.EnableEvents = True

    macroName = "'" & Replace(newWb.Name, "'", "''") & "'!ScenarioPlanning_InitializeCopyResult"
    initialization = Application.Run(macroName)
    If Not IsArray(initialization) Then Err.Raise 5, , "Missing scenario initialization result"
    If LBound(initialization) <> 0 Or UBound(initialization) <> 2 Then Err.Raise 5, , "Invalid scenario initialization result"
    If CLng(initialization(0)) <> 0 Then Err.Raise CLng(initialization(0)), CStr(initialization(1)), CStr(initialization(2))

    newWb.Activate
    Application.ScreenUpdating = oldScreenUpdating
    Application.DisplayAlerts = oldAlerts
    Application.EnableEvents = oldEvents
    Exit Sub

Fail:
    errorNumber = Err.Number: errorSource = Err.Source: errorDescription = Err.Description
    If copyCreated Then
        On Error Resume Next
        If Not reservation Is Nothing Then reservation.Close
        On Error GoTo 0
        cleanupDescription = CleanupFailedScenarioCopy(newPath, newWb)
    End If
    Application.ScreenUpdating = oldScreenUpdating
    Application.DisplayAlerts = oldAlerts
    Application.EnableEvents = oldEvents
    CalcBridge_ShowSingleConsoleMessage "STOP", TXT_GANTT_SCENARIO_CREATE_ERROR, _
        TextCatalog_Arguments("Error", CStr(errorNumber) & " | " & errorSource & " | " & errorDescription & cleanupDescription)

End Sub

' Ferme et supprime seulement le chemin réservé par le créateur ; un échec conserve le chemin exact et son diagnostic en complément de l'erreur initiale.
Private Function CleanupFailedScenarioCopy(ByVal ownedPath As String, ByRef ownedBook As Workbook) As String
    Dim candidate As Workbook, expectedName As String, macroPrefix As String
    Dim oldEvents As Boolean, oldAlerts As Boolean, cleanupError As String
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts
    On Error GoTo Failed
    If Len(ownedPath) = 0 Then Err.Raise 5, , "Missing scenario copy identity"
    If StrComp(ownedPath, ThisWorkbook.FullName, vbTextCompare) = 0 Then Err.Raise 5, , "Source workbook is not a scenario copy"
    expectedName = CreateObject("Scripting.FileSystemObject").GetFileName(ownedPath)
    If ownedBook Is Nothing Then
        For Each candidate In Application.Workbooks
            If StrComp(candidate.FullName, ownedPath, vbTextCompare) = 0 And StrComp(candidate.Name, expectedName, vbTextCompare) = 0 Then
                Set ownedBook = candidate
                Exit For
            End If
        Next candidate
    End If
    If Not ownedBook Is Nothing Then
        If ownedBook Is ThisWorkbook Then Err.Raise 5, , "Source workbook cannot be closed"
        If StrComp(ownedBook.FullName, ownedPath, vbTextCompare) <> 0 Or StrComp(ownedBook.Name, expectedName, vbTextCompare) <> 0 Then
            Err.Raise 5, , "Scenario workbook identity mismatch"
        End If
        Application.EnableEvents = False: Application.DisplayAlerts = False
        macroPrefix = "'" & Replace(ownedBook.Name, "'", "''") & "'!"
        Application.Run macroPrefix & "GanttDrag_StopWatch", False
        Application.Run macroPrefix & "PEConsole_WheelDetach"
        If Not CBool(Application.Run(macroPrefix & "ProjectTutorial_BeforeClose")) Then Err.Raise 5, , "Scenario tutorial cleanup refused"
        ownedBook.Close SaveChanges:=False
        Set ownedBook = Nothing
    End If
    If CreateObject("Scripting.FileSystemObject").FileExists(ownedPath) Then Kill ownedPath
CleanExit:
    Application.EnableEvents = oldEvents: Application.DisplayAlerts = oldAlerts
    CleanupFailedScenarioCopy = cleanupError
    Exit Function
Failed:
    cleanupError = vbCrLf & TextCatalog_Format("GANTT.SCENARIO.CREATE.CLEANUP_FAILED", Gantt_CurrentLanguage(), _
        TextCatalog_Arguments("Path", ownedPath, "Error", CStr(Err.Number) & ": " & Err.Description))
    Resume CleanExit
End Function

' Construit un nom de copie SCENARIO horodaté à côté du classeur et ajoute un suffixe si ce nom existe déjà.
Private Function BuildScenarioPlanningCopyPath() As String

    Dim folderPath As String
    Dim fileName As String
    Dim baseName As String
    Dim extName As String
    Dim dotPos As Long
    Dim candidate As String
    Dim suffix As Long
    Dim stamp As String

    folderPath = ThisWorkbook.Path
    fileName = ThisWorkbook.Name
    dotPos = InStrRev(fileName, ".")
    stamp = Format$(Now, "yyyymmdd_hhnn")

    If dotPos > 0 Then
        baseName = Left$(fileName, dotPos - 1)
        extName = Mid$(fileName, dotPos)
    Else
        baseName = fileName
        extName = ".xlsm"
    End If

    candidate = folderPath & Application.PathSeparator & baseName & "_SCENARIO_" & stamp & extName
    suffix = 1

    Do While Len(Dir$(candidate)) > 0
        suffix = suffix + 1
        candidate = folderPath & Application.PathSeparator & baseName & "_SCENARIO_" & stamp & "_" & Format$(suffix, "00") & extName
    Loop

    BuildScenarioPlanningCopyPath = candidate

End Function

' Conserve le point d'entrée historique, son choix de propagation ou de présentation, et délègue l'initialisation à l'unique traitement commun.
Public Sub InitializeScenarioPlanningCopyFromCurrentWorkbook(Optional ByVal propagateErrors As Boolean = False)
    Dim result As Variant
    result = ScenarioPlanning_InitializeCopyResult()
    If CLng(result(0)) = 0 Then Exit Sub
    If propagateErrors Then Err.Raise CLng(result(0)), CStr(result(1)), CStr(result(2))
    CalcBridge_ShowSingleConsoleMessage "STOP", "GANTT.SCENARIO.INITIALIZE.ERROR", _
        TextCatalog_Arguments("Error", CStr(result(0)) & " | " & CStr(result(1)) & " | " & CStr(result(2)))
End Sub

' Initialise et sauvegarde la copie par le traitement existant ; renvoie numéro/source/description pour traverser Application.Run sans exception VBA non interceptée dans le projet enfant.
Public Function ScenarioPlanning_InitializeCopyResult() As Variant

    Dim oldScreenUpdating As Boolean
    Dim oldEvents As Boolean
    Dim oldAlerts As Boolean
    Dim inputGuardToken As Long
    Dim forcedUpdateGuardToken As Long
    Dim priorReceipt As Variant, updateReceipt As Variant
    Dim failureNumber As Long, failureSource As String, failureDescription As String

    On Error GoTo Fail

    oldScreenUpdating = Application.ScreenUpdating
    oldEvents = Application.EnableEvents
    oldAlerts = Application.DisplayAlerts

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    inputGuardToken = OpenAuthorizedWBSWriteScope( _
        "ScenarioFork", Array( _
            SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_BASELINE_START), _
            SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_BASELINE_DURATION), _
            SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_FORECAST_START), _
            SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_FORECAST_FINISH), _
            SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_ACTUAL_START), _
            SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_ACTUAL_FINISH), _
            SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_PROGRESS_PERCENT)))
    Application.EnableEvents = True
    ApplyScenarioBaselineToWBS_CurrentWorkbook
    Application.EnableEvents = False
    CloseAuthorizedWBSWriteScope inputGuardToken
    inputGuardToken = 0

    Constraints_DeactivateAll
    EventHistory_ResetRuntimeStorage
    GanttSimulation_ResetToNormal False

    Application.EnableEvents = oldEvents
    forcedUpdateGuardToken = OpenAuthorizedWBSWriteScope( _
        "ScenarioForkForcedUpdate", ScenarioForkCalculatedWBSColumns())
    priorReceipt = WorkflowCommand_LastResult("Run_Forced_Planning_Update")
    Run_Forced_Planning_Update
    updateReceipt = WorkflowCommand_LastResult("Run_Forced_Planning_Update")
    If CLng(updateReceipt(0)) <= CLng(priorReceipt(0)) Or _
        (CStr(updateReceipt(2)) <> "SUCCESS" And CStr(updateReceipt(2)) <> "WARNING_NONBLOCKING") Or _
        CalcEngine_HasBlockingErrorsForState() Then
        Err.Raise 5, "InitializeScenarioPlanningCopyFromCurrentWorkbook", _
            PlanningMessageText_Format("GANTT.ERROR.UPDATE_NOT_READY")
    End If

    ThisWorkbook.Save
    If Not ThisWorkbook.Saved Then Err.Raise 5, "ScenarioPlanning_InitializeCopyResult", _
        TextCatalog_Get("GANTT.SCENARIO.CREATE.SAVE_FAILED", Gantt_CurrentLanguage())
    CloseAuthorizedWBSWriteScope forcedUpdateGuardToken
    forcedUpdateGuardToken = 0

CleanExit:
    On Error Resume Next
    CloseAuthorizedWBSWriteScope forcedUpdateGuardToken
    CloseAuthorizedWBSWriteScope inputGuardToken
    On Error GoTo 0
    Application.DisplayAlerts = oldAlerts
    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEvents
    ScenarioPlanning_InitializeCopyResult = Array(failureNumber, failureSource, failureDescription)
    Exit Function

Fail:
    failureNumber = Err.Number
    failureSource = Err.Source
    failureDescription = Err.Description
    CalcState_MarkDirty
    Resume CleanExit

End Function

' Liste les titres physiques des colonnes calculées dont la mise à jour forcée est autorisée pendant l'initialisation de la copie.
Private Function ScenarioForkCalculatedWBSColumns() As Variant

    ScenarioForkCalculatedWBSColumns = Array( _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_BASELINE_FINISH), _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_ACTUAL_DURATION), _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_CALCULATED_START), _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_CALCULATED_FINISH), _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_CALCULATED_DURATION), _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_START_VARIANCE), _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_FINISH_VARIANCE), _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_DURATION_VARIANCE), _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_DRIVING_LOGIC), _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_CRITICAL_PATH), _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_LONGEST_PATH), _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_CRITICAL_PATH_REX), _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_TOTAL_FLOAT), _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_FREE_FLOAT), _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_TOTAL_FLOAT_REX), _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_FREE_FLOAT_REX), _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_DEADLINE_FLOAT))

End Function

' Transfère début, durée positive et avancement du scénario aux tâches ordinaires correspondantes ; pour toutes les lignes de scénario retrouvées, efface les dates réelles et prévisionnelles.
Private Sub ApplyScenarioBaselineToWBS_CurrentWorkbook()

    Dim wsWBS As Worksheet
    Dim tblWBS As ListObject
    Dim mapWBS As Object
    Dim scenarioById As Object
    Dim arrWBS As Variant
    Dim scenarioValues As Variant
    Dim r As Long
    Dim idVal As String
    Dim scenarioStart As Variant
    Dim scenarioDuration As Variant
    Dim scenarioProgress As Variant
    Dim isScenarioSummary As Boolean
    Dim isScenarioLOE As Boolean
    Dim writeScenarioInputs As Boolean
    Dim hasValidScenarioBaseline As Boolean
    Dim dateFormat As String

    Set wsWBS = ThisWorkbook.Worksheets(WBS_SHEET)
    Set tblWBS = wsWBS.ListObjects(WBS_TABLE)
    If tblWBS.DataBodyRange Is Nothing Then Exit Sub

    Set mapWBS = CanonicalIdentity_BuildColumnMap(tblWBS)
    RequireScenarioForkColumns mapWBS
    Set scenarioById = GanttSimulation_BuildScenarioBaselineById()
    If scenarioById.Count = 0 Then Exit Sub
    arrWBS = tblWBS.DataBodyRange.value

    For r = 1 To UBound(arrWBS, 1)
        idVal = Trim$(CStr(arrWBS(r, mapWBS(VTS_COL_ID))))
        If idVal <> "" And scenarioById.Exists(idVal) Then
            scenarioValues = scenarioById(idVal)
            scenarioStart = scenarioValues(0)
            scenarioDuration = scenarioValues(1)
            scenarioProgress = scenarioValues(2)
            isScenarioSummary = CBool(scenarioValues(3))
            isScenarioLOE = CBool(scenarioValues(4))
            writeScenarioInputs = (Not isScenarioSummary) And (Not isScenarioLOE)
            hasValidScenarioBaseline = HasValue(scenarioStart) And IsScenarioForkPositiveDuration(scenarioDuration)

            If writeScenarioInputs Then
                If hasValidScenarioBaseline Then
                    tblWBS.DataBodyRange.cells(r, mapWBS(VTS_COL_BASELINE_START)).value = scenarioStart
                    tblWBS.DataBodyRange.cells(r, mapWBS(VTS_COL_BASELINE_DURATION)).value = scenarioDuration
                End If
                If HasValue(scenarioProgress) Then tblWBS.DataBodyRange.cells(r, mapWBS(VTS_COL_PROGRESS_PERCENT)).value = scenarioProgress
            End If

            tblWBS.DataBodyRange.cells(r, mapWBS(VTS_COL_FORECAST_START)).ClearContents
            tblWBS.DataBodyRange.cells(r, mapWBS(VTS_COL_FORECAST_FINISH)).ClearContents
            tblWBS.DataBodyRange.cells(r, mapWBS(VTS_COL_ACTUAL_START)).ClearContents
            tblWBS.DataBodyRange.cells(r, mapWBS(VTS_COL_ACTUAL_FINISH)).ClearContents
        End If
    Next r

    dateFormat = Settings_GetDateNumberFormat()
    SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_BASELINE_START).DataBodyRange.NumberFormat = dateFormat
    SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_BASELINE_DURATION).DataBodyRange.NumberFormat = "0"
    SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_FORECAST_START).DataBodyRange.NumberFormat = dateFormat
    SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_FORECAST_FINISH).DataBodyRange.NumberFormat = dateFormat
    SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_ACTUAL_START).DataBodyRange.NumberFormat = dateFormat
    SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_ACTUAL_FINISH).DataBodyRange.NumberFormat = dateFormat
    SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_PROGRESS_PERCENT).DataBodyRange.NumberFormat = "0%"

End Sub

' Exige les colonnes d'identité, référence, dates réelles et prévisionnelles et avancement avant le transfert vers la copie.
Private Sub RequireScenarioForkColumns(ByVal mapWBS As Object)

    Dim c As Variant
    For Each c In Array(VTS_COL_ID, VTS_COL_BASELINE_START, VTS_COL_BASELINE_DURATION, _
                        VTS_COL_FORECAST_START, VTS_COL_FORECAST_FINISH, _
                        VTS_COL_ACTUAL_START, VTS_COL_ACTUAL_FINISH, VTS_COL_PROGRESS_PERCENT)
        If Not mapWBS.Exists(CStr(c)) Then Err.Raise vbObjectError + 1290, , _
            PlanningMessageText_Format("GANTT.ERROR.MISSING_WBS_COLUMN", _
                TextCatalog_Arguments("Column", CStr(c)), TextCatalog_Arguments("Column", CStr(c)))
    Next c

End Sub

' N'accepte comme durée de référence transférable qu'une valeur renseignée, numérique et strictement positive.
Private Function IsScenarioForkPositiveDuration(ByVal value As Variant) As Boolean

    If Not HasValue(value) Then Exit Function
    If Not IsNumeric(value) Then Exit Function

    IsScenarioForkPositiveDuration = (CDbl(value) > 0)

End Function
