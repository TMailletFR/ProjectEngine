Attribute VB_Name = "mod_GanttLive"
Option Explicit

' Nom et mission : mod_GanttLive relie les commandes de simulation Gantt aux services et aux valeurs à afficher.
' Responsabilité : exposer les appels Test, scénario et verrouillage, lire les résultats par ID et choisir les valeurs normales ou simulées utilisables.
' Entrées : options d'exécution, données WBS calculées, mode de simulation et projections de résultats et d'analyses de test.
' Sorties : résultat de transaction, messages, indicateur de reconstruction et valeurs de dates, durée, avancement ou chemin à afficher.
' Interactions : les services Test, scénario et verrouillage exécutent les opérations ; GanttSimulation conserve les résultats ; les commandes de feuille sont remises en conformité après les appels.
' Limites : ne possède ni moteur de calcul ni renderer autonome ; une ligne simulée en erreur n'est pas utilisée pour remplacer les valeurs normales affichées.


'===============================================================================
' DOMAINE / DOMAIN : Gantt
'
' FR
' Conserve la facade historique des workflows TEST, SCENARIO et LOCK et leurs APIs renderer/drag.
' Ne doit pas contourner les contrats publics des autres domaines.
'
' EN
' Retains the historical TEST, SCENARIO and LOCK facade and its renderer/drag APIs.
' Must not bypass public contracts owned by other domains.
'
' CONTRATS / CONTRACTS : GanttLive_SafeEmptyState, Run_Gantt_Test_Engine, GanttLive_RunTestTransaction, GanttLive_BuildTestByIdMap, GanttLive_BuildBaseByIdMap, GanttLive_HasRenderableTestDelta, GanttLive_GetDisplayStart, GanttLive_GetDisplayFinish
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================

Private Const GANTT_SHEET As String = "GANTT"
Private Const WBS_SHEET As String = "WBS"
Private Const WBS_TABLE As String = "tbl_WBS"
Private Const CALC_SHEET As String = "CALC"
Private Const CALC_TABLE As String = "tbl_CALC"


Private Const GANTT_FIRST_TASK_ROW As Long = 4
Private Const GANTT_COL_WBS As Long = 1

Private Const COL_TEST_START As Long = 5
Private Const COL_TEST_FINISH As Long = 6
Private Const COL_TEST_PROGRESS As Long = 9

' Efface demande de rendu simulé, mode de simulation actif et résultats de simulation pour ramener la couche Live à un état vide.
Public Sub GanttLive_SafeEmptyState()

    GanttLive_ClearTestRenderRequest
    GanttLive_ClearActiveSimulationMode
    ClearCalcGanttTestResults

End Sub

' Délègue le test au service propriétaire avec ses options et résultats de transaction, puis remet en conformité les commandes de présentation de la feuille.
Public Sub Run_Gantt_Test_Engine( _
    Optional ByVal silentMode As Boolean = False, _
    Optional ByRef transactionSucceeded As Variant, _
    Optional ByRef transactionMessages As Variant, _
    Optional ByRef transactionGanttRebuilt As Variant, _
    Optional ByVal recordSilentMessages As Boolean = True)

    GanttTestService_RunTestEngine _
        silentMode, _
        transactionSucceeded, _
        transactionMessages, _
        transactionGanttRebuilt, _
        recordSilentMessages

    GanttUiControls_EnsureCanonical ThisWorkbook.Worksheets(GANTT_SHEET)

End Sub

' Lance un test silencieux sans enregistrement automatique de ses messages et restitue à l'appelant les messages, le succès annoncé et l'indication de reconstruction du Gantt.
Public Function GanttLive_RunTestTransaction( _
    ByRef consoleMessages As Collection, _
    ByRef ganttRebuilt As Boolean) As Boolean

    Dim transactionSucceeded As Variant
    Dim transactionMessages As Variant
    Dim transactionGanttRebuilt As Variant

    Set consoleMessages = New Collection
    ganttRebuilt = False

    Run_Gantt_Test_Engine _
        True, _
        transactionSucceeded, _
        transactionMessages, _
        transactionGanttRebuilt, _
        False

    If IsObject(transactionMessages) Then
        Set consoleMessages = transactionMessages
    End If

    If Not IsEmpty(transactionGanttRebuilt) Then
        ganttRebuilt = CBool(transactionGanttRebuilt)
    End If

    If Not IsEmpty(transactionSucceeded) Then
        GanttLive_RunTestTransaction = CBool(transactionSucceeded)
    End If

End Function

' Fournit la projection analytique TEST si elle est courante et correspond au mode demandé ; sinon lit les résultats de simulation usuels.
Public Function GanttLive_BuildTestByIdMap() As Object

    Dim renderMode As String

    renderMode = GanttLive_GetPendingRenderMode()
    If renderMode = "" Then renderMode = GanttLive_GetActiveSimulationMode()

    If renderMode = "TEST" And GanttTestAnalyticsSnapshot_IsCurrent() Then
        Set GanttLive_BuildTestByIdMap = GanttTestAnalyticsSnapshot_GetProjectionById()
    Else
        Set GanttLive_BuildTestByIdMap = GanttSimulation_BuildResultByIdMap()
    End If

End Function

' Indique que le mode effectif est TEST et que son instantané analytique est encore courant, condition nécessaire à son utilisation pour les couleurs de chemin.
Public Function GanttLive_IsTestAnalyticsProjectionActive() As Boolean

    Dim renderMode As String

    renderMode = GanttLive_GetPendingRenderMode()
    If renderMode = "" Then renderMode = GanttLive_GetActiveSimulationMode()
    GanttLive_IsTestAnalyticsProjectionActive = _
        (renderMode = "TEST" And GanttTestAnalyticsSnapshot_IsCurrent())

End Function


' Lit le chemin critique ou le plus long dans une ligne de projection TEST assez complète ; ne fournit pas de valeur pour les autres modes.
Public Function GanttLive_GetDisplayAnalyticsPath( _
    ByVal idVal As String, _
    ByVal testById As Object, _
    ByVal isTestMode As Boolean, _
    ByVal pathColumnKey As String) As String

    Dim renderMode As String

    If Not isTestMode Then Exit Function
    renderMode = GanttLive_GetPendingRenderMode()
    If renderMode = "" Then renderMode = GanttLive_GetActiveSimulationMode()
    If renderMode <> "TEST" Then Exit Function
    If testById Is Nothing Then Exit Function
    If Not testById.Exists(idVal) Then Exit Function
    If UBound(testById(idVal)) < 10 Then Exit Function

    Select Case pathColumnKey
        Case VTS_COL_CRITICAL_PATH
            GanttLive_GetDisplayAnalyticsPath = CStr(testById(idVal)(9))
        Case VTS_COL_LONGEST_PATH
            GanttLive_GetDisplayAnalyticsPath = CStr(testById(idVal)(10))
    End Select

End Function

' Lit en bloc les dates, durée, avancement et calendrier calculés de WBS et les indexe par ID pour le rendu normal et les comparaisons de simulation.
Public Function GanttLive_BuildBaseByIdMap() As Object

    Dim perfScope As clsPerfScope

    Dim d As Object
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim mapWBS As Object
    Dim arr As Variant
    Dim r As Long
    Dim idVal As String

    Set perfScope = Profiler_BeginScope("GanttLive_BuildBaseByIdMap", "Excel Read")

    Set d = CreateObject("Scripting.Dictionary")

    On Error GoTo SafeExit

    Set ws = ThisWorkbook.Worksheets(WBS_SHEET)
    Set tbl = ws.ListObjects(WBS_TABLE)

    If tbl.DataBodyRange Is Nothing Then
        Set GanttLive_BuildBaseByIdMap = d
        Exit Function
    End If

    Set mapWBS = CanonicalIdentity_BuildColumnMap(tbl)
    arr = tbl.DataBodyRange.value

    For r = 1 To UBound(arr, 1)
        idVal = Trim$(CStr(arr(r, mapWBS(VTS_COL_ID))))

        If idVal <> "" Then
            d(idVal) = Array( _
                GetCellValue(arr(r, mapWBS(VTS_COL_CALCULATED_START))), _
                GetCellValue(arr(r, mapWBS(VTS_COL_CALCULATED_FINISH))), _
                GetCellValue(arr(r, mapWBS(VTS_COL_CALCULATED_DURATION))), _
                GetCellValue(arr(r, mapWBS(VTS_COL_PROGRESS_PERCENT))), _
                NormalizeCalendarType(arr(r, mapWBS(VTS_COL_CAL))) _
            )
        End If
    Next r

SafeExit:
    Set GanttLive_BuildBaseByIdMap = d

End Function

' Déclenche le contour de différence seulement si début, fin ou avancement simulés diffèrent de la base et si la ligne de test ne porte pas d'erreur.
Public Function GanttLive_HasRenderableTestDelta(ByVal idVal As String, ByVal baseById As Object, ByVal testById As Object) As Boolean

    Dim baseData As Variant
    Dim testData As Variant

    If idVal = "" Then Exit Function
    If Not baseById.Exists(idVal) Then Exit Function
    If Not testById.Exists(idVal) Then Exit Function

    baseData = baseById(idVal)
    testData = testById(idVal)

    ' Pas de contour si la ligne test est en erreur
    If Trim$(CStr(testData(5))) <> "" Then Exit Function

    ' Contour si le rendu simulé affiché diffère du rendu de base
    If ValuesDiffer(baseData(0), testData(0)) Then
        GanttLive_HasRenderableTestDelta = True
        Exit Function
    End If

    If ValuesDiffer(baseData(1), testData(1)) Then
        GanttLive_HasRenderableTestDelta = True
        Exit Function
    End If

    If ValuesDiffer(baseData(3), testData(3)) Then
        GanttLive_HasRenderableTestDelta = True
        Exit Function
    End If

End Function

' Préfère le début simulé présent d'une ligne sans erreur en mode test, puis revient au début normal connu pour cette tâche.
Public Function GanttLive_GetDisplayStart(ByVal idVal As String, ByVal baseById As Object, ByVal testById As Object, ByVal isTestMode As Boolean) As Variant

    If isTestMode Then
        If testById.Exists(idVal) Then
            If Trim$(CStr(testById(idVal)(5))) = "" Then
                If HasValue(testById(idVal)(0)) Then
                    GanttLive_GetDisplayStart = testById(idVal)(0)
                    Exit Function
                End If
            End If
        End If
    End If

    If baseById.Exists(idVal) Then
        GanttLive_GetDisplayStart = baseById(idVal)(0)
    Else
        GanttLive_GetDisplayStart = Empty
    End If

End Function

' Choisit la fin simulée présente et sans erreur lorsque la simulation est affichée ; sinon utilise la fin normale disponible.
Public Function GanttLive_GetDisplayFinish(ByVal idVal As String, ByVal baseById As Object, ByVal testById As Object, ByVal isTestMode As Boolean) As Variant

    If isTestMode Then
        If testById.Exists(idVal) Then
            If Trim$(CStr(testById(idVal)(5))) = "" Then
                If HasValue(testById(idVal)(1)) Then
                    GanttLive_GetDisplayFinish = testById(idVal)(1)
                    Exit Function
                End If
            End If
        End If
    End If

    If baseById.Exists(idVal) Then
        GanttLive_GetDisplayFinish = baseById(idVal)(1)
    Else
        GanttLive_GetDisplayFinish = Empty
    End If

End Function

' Expose la durée simulée utilisable en mode test, avec repli sur la durée normale si le résultat manque ou est en erreur.
Public Function GanttLive_GetDisplayDuration(ByVal idVal As String, ByVal baseById As Object, ByVal testById As Object, ByVal isTestMode As Boolean) As Variant

    If isTestMode Then
        If testById.Exists(idVal) Then
            If Trim$(CStr(testById(idVal)(5))) = "" Then
                If HasValue(testById(idVal)(2)) Then
                    GanttLive_GetDisplayDuration = testById(idVal)(2)
                    Exit Function
                End If
            End If
        End If
    End If

    If baseById.Exists(idVal) Then
        GanttLive_GetDisplayDuration = baseById(idVal)(2)
    Else
        GanttLive_GetDisplayDuration = Empty
    End If

End Function

' Expose l'avancement simulé présent d'une ligne sans erreur, ou l'avancement normal lorsque cette substitution n'est pas possible.
Public Function GanttLive_GetDisplayProgress(ByVal idVal As String, ByVal baseById As Object, ByVal testById As Object, ByVal isTestMode As Boolean) As Variant

    If isTestMode Then
        If testById.Exists(idVal) Then
            If Trim$(CStr(testById(idVal)(5))) = "" Then
                If HasValue(testById(idVal)(3)) Then
                    GanttLive_GetDisplayProgress = testById(idVal)(3)
                    Exit Function
                End If
            End If
        End If
    End If

    If baseById.Exists(idVal) Then
        GanttLive_GetDisplayProgress = baseById(idVal)(3)
    Else
        GanttLive_GetDisplayProgress = Empty
    End If

End Function

' Confie la validation des modifications au service de verrouillage puis rétablit les commandes de présentation du Gantt.
Public Sub Run_Gantt_Lock_Changes()

    GanttLockService_RunLockChanges
    GanttUiControls_EnsureCanonical ThisWorkbook.Worksheets(GANTT_SHEET)

End Sub

' Détecte un écart sur les seuls champs de test effectivement renseignés ; une saisie vide ne signifie pas qu'il faut effacer la valeur normale.
Public Function HasMeaningfulLockDelta( _
    ByVal baseStart As Variant, _
    ByVal baseFinish As Variant, _
    ByVal baseProgress As Variant, _
    ByVal testStart As Variant, _
    ByVal testFinish As Variant, _
    ByVal testProgress As Variant) As Boolean

    If HasValue(testStart) Then
        If ValuesDiffer(baseStart, testStart) Then
            HasMeaningfulLockDelta = True
            Exit Function
        End If
    End If

    If HasValue(testFinish) Then
        If ValuesDiffer(baseFinish, testFinish) Then
            HasMeaningfulLockDelta = True
            Exit Function
        End If
    End If

    If HasValue(testProgress) Then
        If ValuesDiffer(baseProgress, testProgress) Then
            HasMeaningfulLockDelta = True
            Exit Function
        End If
    End If

End Function

' Demande au stockage commun des simulations de vider ses résultats, sans les effacer par une implémentation locale.
Public Sub ClearCalcGanttTestResults()

    GanttSimulation_ClearResults

End Sub

' Délègue l'exécution du scénario et ses sorties au service dédié, puis remet les commandes de feuille en conformité.
Public Sub Run_Gantt_Scenario_Engine( _
    Optional ByVal silentMode As Boolean = False, _
    Optional ByRef transactionSucceeded As Variant, _
    Optional ByRef transactionMessages As Variant, _
    Optional ByRef transactionGanttRebuilt As Variant, _
    Optional ByVal recordSilentMessages As Boolean = True)

    GanttScenarioService_RunScenarioEngine _
        silentMode, _
        transactionSucceeded, _
        transactionMessages, _
        transactionGanttRebuilt, _
        recordSilentMessages

    GanttUiControls_EnsureCanonical ThisWorkbook.Worksheets(GANTT_SHEET)

End Sub

' Exécute un scénario silencieux sans journaliser automatiquement ses messages et renvoie au workflow appelant les sorties de transaction disponibles.
Public Function GanttLive_RunScenarioTransaction( _
    ByRef consoleMessages As Collection, _
    ByRef ganttRebuilt As Boolean) As Boolean

    Dim transactionSucceeded As Variant
    Dim transactionMessages As Variant
    Dim transactionGanttRebuilt As Variant

    Set consoleMessages = New Collection
    ganttRebuilt = False

    Run_Gantt_Scenario_Engine _
        True, _
        transactionSucceeded, _
        transactionMessages, _
        transactionGanttRebuilt, _
        False

    If IsObject(transactionMessages) Then
        Set consoleMessages = transactionMessages
    End If

    If Not IsEmpty(transactionGanttRebuilt) Then
        ganttRebuilt = CBool(transactionGanttRebuilt)
    End If

    If Not IsEmpty(transactionSucceeded) Then
        GanttLive_RunScenarioTransaction = CBool(transactionSucceeded)
    End If

End Function
