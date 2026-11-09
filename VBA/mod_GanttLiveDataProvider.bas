Attribute VB_Name = "mod_GanttLiveDataProvider"
Option Explicit

' Nom et mission : mod_GanttLiveDataProvider prépare les lectures et correspondances nécessaires aux simulations TEST et SCENARIO.
' Responsabilité : lit les saisies Gantt, rapproche WBS et CALC et prépare des index de tâches, contraintes et relations en mémoire.
' Entrées : feuilles GANTT, WBS et CALC, table de simulation et réseau canonique de dépendances.
' Sorties : présence de saisies, index de lignes et de valeurs par identifiant, relations de prédécesseurs et diagnostics de structure.
' Interactions : utilise le schéma visible et l'identité canonique ; lit les liens auprès de ParsedPlanningNetwork pour les consommateurs de simulation.
' Limites : ne lance pas de simulation et ne possède pas le rendu ; les index retournés appartiennent au workflow appelant et les recherches de dernière ligne ne filtrent pas les lignes masquées.


'===============================================================================
' DOMAINE / DOMAIN : Gantt
'
' FR
' Lit et projette les donnees necessaires au domaine sans porter sa politique metier.
' Ne rend aucune UI et ne lance aucun moteur.
'
' EN
' Reads and projects domain data without owning business policy.
' Does not render UI or run an engine.
'
' CONTRATS / CONTRACTS : GanttLive_HasAnyTestInput, GanttLive_HasAnyGanttTestInputFast, BuildGanttRowByWbsMap, ValidateGanttTestSourceColumns, FindGanttRowByWBS, GetParentIdFromWBS, GetLastGanttRow_Live, BuildCalcConstraintByIdMap_GanttLive, BuildTaskNameByIdFromWbs_Live, BuildCalcByIdMap_Live
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================

Private Const GANTT_SHEET As String = "GANTT"
Private Const WBS_SHEET As String = "WBS"
Private Const WBS_TABLE As String = "tbl_WBS"
Private Const CALC_SHEET As String = "CALC"
Private Const CALC_TABLE As String = "tbl_CALC"

Private Const GANTT_FIRST_TASK_ROW As Long = 5
Private Const GANTT_COL_WBS As Long = 1
Private Const GANTT_COL_TEST_START As Long = 5
Private Const GANTT_COL_TEST_FINISH As Long = 6
Private Const GANTT_COL_TEST_PROGRESS As Long = 9

' Recherche dans la table de simulation une ligne dont le marqueur Any Test Value vaut YES.
Public Function GanttLive_HasAnyTestInput(ByVal tblTest As ListObject) As Boolean

    Dim arr As Variant
    Dim mapTest As Object
    Dim r As Long

    If tblTest Is Nothing Then Exit Function
    If tblTest.DataBodyRange Is Nothing Then Exit Function

    Set mapTest = CanonicalIdentity_BuildColumnMap(tblTest)
    arr = tblTest.DataBodyRange.value

    For r = 1 To UBound(arr, 1)
        If Trim$(CStr(arr(r, mapTest("Any Test Value")))) = "YES" Then
            GanttLive_HasAnyTestInput = True
            Exit Function
        End If
    Next r

End Function

' Détecte une hypothèse dans les trois colonnes éditables par lectures groupées, sans construire de table de simulation ni parcourir les formes.
Public Function GanttLive_HasAnyGanttTestInputFast(ByVal ws As Worksheet) As Boolean

    Dim lastRow As Long
    Dim startValues As Variant
    Dim finishValues As Variant
    Dim progressValues As Variant
    Dim r As Long

    If ws Is Nothing Then Exit Function

    lastRow = GetLastGanttRow_Live(ws)
    If lastRow < GANTT_FIRST_TASK_ROW Then Exit Function

    startValues = ws.Range( _
        ws.Cells(GANTT_FIRST_TASK_ROW, GANTT_COL_TEST_START), _
        ws.Cells(lastRow, GANTT_COL_TEST_START)).Value2
    finishValues = ws.Range( _
        ws.Cells(GANTT_FIRST_TASK_ROW, GANTT_COL_TEST_FINISH), _
        ws.Cells(lastRow, GANTT_COL_TEST_FINISH)).Value2
    progressValues = ws.Range( _
        ws.Cells(GANTT_FIRST_TASK_ROW, GANTT_COL_TEST_PROGRESS), _
        ws.Cells(lastRow, GANTT_COL_TEST_PROGRESS)).Value2

    For r = 1 To UBound(startValues, 1)
        If HasValue(startValues(r, 1)) Or _
           HasValue(finishValues(r, 1)) Or _
           HasValue(progressValues(r, 1)) Then
            GanttLive_HasAnyGanttTestInputFast = True
            Exit Function
        End If
    Next r

End Function

' Prépare pour le workflow appelant un index WBS vers ligne Gantt, par lecture groupée, puis complète les codes absents à partir de l'ordre de la WBS.
Public Function BuildGanttRowByWbsMap(ByVal ws As Worksheet) As Object

    Dim result As Object
    Dim lastRow As Long
    Dim values As Variant
    Dim wbsValues As Variant
    Dim tblWBS As ListObject
    Dim wbsColumnIndex As Long
    Dim r As Long
    Dim wbsVal As String

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare

    If ws Is Nothing Then
        Set BuildGanttRowByWbsMap = result
        Exit Function
    End If

    lastRow = GetLastGanttRow_Live(ws)
    If lastRow < GANTT_FIRST_TASK_ROW Then
        Set BuildGanttRowByWbsMap = result
        Exit Function
    End If

    values = ws.Range( _
        ws.Cells(GANTT_FIRST_TASK_ROW, GANTT_COL_WBS), _
        ws.Cells(lastRow, GANTT_COL_WBS)).Value2

    For r = 1 To UBound(values, 1)
        wbsVal = NormalizeWBS(CStr(values(r, 1)))
        If wbsVal <> "" Then
            If Not result.Exists(wbsVal) Then result(wbsVal) = GANTT_FIRST_TASK_ROW + r - 1
        End If
    Next r

    On Error Resume Next
    Set tblWBS = ThisWorkbook.Worksheets(WBS_SHEET).ListObjects(WBS_TABLE)
    On Error GoTo 0

    If Not tblWBS Is Nothing Then
        If Not tblWBS.DataBodyRange Is Nothing Then
            wbsColumnIndex = SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_WBS).Index
            wbsValues = tblWBS.DataBodyRange.Columns(wbsColumnIndex).Value2

            For r = 1 To UBound(wbsValues, 1)
                wbsVal = NormalizeWBS(CStr(wbsValues(r, 1)))
                If wbsVal <> "" Then
                    If Not result.Exists(wbsVal) Then result(wbsVal) = GANTT_FIRST_TASK_ROW + r - 1
                End If
            Next r
        End If
    End If

    Set BuildGanttRowByWbsMap = result

End Function

' Vérifie les colonnes WBS et CALC nécessaires pour préparer des données de simulation fidèles aux saisies et résultats du planning.
Public Sub ValidateGanttTestSourceColumns(ByVal mapWBS As Object, ByVal mapCalc As Object)

    Dim reqWBS As Variant
    Dim reqCalc As Variant
    Dim c As Variant

    reqWBS = Array( _
        VTS_COL_ID, VTS_COL_WBS, VTS_COL_TASK_TYPE, VTS_COL_CAL, _
        VTS_COL_CALCULATED_START, VTS_COL_CALCULATED_FINISH, VTS_COL_CALCULATED_DURATION, _
        VTS_COL_PROGRESS_PERCENT, VTS_COL_DRIVING_LOGIC, _
        VTS_COL_ACTUAL_START, VTS_COL_ACTUAL_FINISH, _
        VTS_COL_FORECAST_START, VTS_COL_FORECAST_FINISH, _
        VTS_COL_BASELINE_START, VTS_COL_BASELINE_DURATION)

    reqCalc = Array("ID", "Predecessors WBS", "Driving Logic")

    For Each c In reqWBS
        Call RequireMapColumn_GanttLive(mapWBS, "tbl_WBS", CStr(c), "ValidateGanttTestSourceColumns")
    Next c

    For Each c In reqCalc
        Call RequireMapColumn_GanttLive(mapCalc, "tbl_CALC", CStr(c), "ValidateGanttTestSourceColumns")
    Next c

End Sub

' Retrouve la première ligne Gantt portant le code WBS normalisé demandé, ou zéro si elle n'existe pas.
Public Function FindGanttRowByWBS(ByVal ws As Worksheet, ByVal wbsVal As String) As Long

    Dim lastRow As Long
    Dim r As Long

    lastRow = GetLastGanttRow_Live(ws)

    For r = GANTT_FIRST_TASK_ROW To lastRow
        If NormalizeWBS(CStr(ws.Cells(r, GANTT_COL_WBS).value)) = wbsVal Then
            FindGanttRowByWBS = r
            Exit Function
        End If
    Next r

    FindGanttRowByWBS = 0

End Function

' Déduit le code WBS parent puis le résout vers son identifiant dans l'index fourni.
Public Function GetParentIdFromWBS(ByVal wbsVal As String, ByVal wbsToId As Object) As String

    Dim parentWbs As String

    parentWbs = GetParentWBS(wbsVal)

    If parentWbs <> "" Then
        If wbsToId.Exists(parentWbs) Then
            GetParentIdFromWBS = CStr(wbsToId(parentWbs))
            Exit Function
        End If
    End If

    GetParentIdFromWBS = ""

End Function

' Repère la dernière ligne renseignée dans la colonne WBS du Gantt, y compris si elle est masquée, et borne le résultat avant les tâches si la zone est vide.
Public Function GetLastGanttRow_Live(ByVal ws As Worksheet) As Long

    GetLastGanttRow_Live = ws.Cells(ws.rows.Count, GANTT_COL_WBS).End(xlUp).Row

    If GetLastGanttRow_Live < GANTT_FIRST_TASK_ROW Then
        GetLastGanttRow_Live = GANTT_FIRST_TASK_ROW - 1
    End If

End Function

' Charge par identifiant le nom et les champs de contrainte CALC pour préparer le calcul simulé ; conserve aussi les lignes dont les contraintes ne sont pas actives.
Public Function BuildCalcConstraintByIdMap_GanttLive() As Object

    Dim d As Object
    Dim wsCalc As Worksheet
    Dim tblCalc As ListObject
    Dim mapCalc As Object
    Dim arr As Variant
    Dim r As Long
    Dim idVal As String
    Dim req As Variant
    Dim c As Variant

    Set d = CreateObject("Scripting.Dictionary")
    Set wsCalc = ThisWorkbook.Worksheets(CALC_SHEET)
    Set tblCalc = wsCalc.ListObjects(CALC_TABLE)

    If tblCalc.DataBodyRange Is Nothing Then
        Set BuildCalcConstraintByIdMap_GanttLive = d
        Exit Function
    End If

    Set mapCalc = CanonicalIdentity_BuildColumnMap(tblCalc)
    req = Array( _
        "ID", _
        "Task Name", _
        "Constraint Active", _
        "Start Constraint Type", _
        "Start Constraint Date", _
        "Finish Constraint Type", _
        "Finish Constraint Date" _
    )

    For Each c In req
        Call RequireMapColumn_GanttLive(mapCalc, "tbl_CALC", CStr(c), "BuildCalcConstraintByIdMap_GanttLive")
    Next c

    arr = tblCalc.DataBodyRange.value

    For r = 1 To UBound(arr, 1)
        idVal = Trim$(CStr(arr(r, mapCalc("ID"))))

        If idVal <> "" Then
            d(idVal) = Array( _
                arr(r, mapCalc("Task Name")), _
                arr(r, mapCalc("Constraint Active")), _
                arr(r, mapCalc("Start Constraint Type")), _
                GetCellValue(arr(r, mapCalc("Start Constraint Date"))), _
                arr(r, mapCalc("Finish Constraint Type")), _
                GetCellValue(arr(r, mapCalc("Finish Constraint Date"))) _
            )
        End If
    Next r

    Set BuildCalcConstraintByIdMap_GanttLive = d

End Function

' Charge les noms de tâches WBS par identifiant pour enrichir les données et diagnostics de simulation.
Public Function BuildTaskNameByIdFromWbs_Live() As Object

    Dim d As Object
    Dim wsWBS As Worksheet
    Dim tblWBS As ListObject
    Dim mapWBS As Object
    Dim arr As Variant
    Dim r As Long
    Dim idVal As String

    Set d = CreateObject("Scripting.Dictionary")
    Set wsWBS = ThisWorkbook.Worksheets(WBS_SHEET)
    Set tblWBS = wsWBS.ListObjects(WBS_TABLE)

    If tblWBS.DataBodyRange Is Nothing Then
        Set BuildTaskNameByIdFromWbs_Live = d
        Exit Function
    End If

    Set mapWBS = CanonicalIdentity_BuildColumnMap(tblWBS)

    Call RequireMapColumn_GanttLive(mapWBS, "tbl_WBS", VTS_COL_ID, "BuildTaskNameByIdFromWbs_Live")
    Call RequireMapColumn_GanttLive(mapWBS, "tbl_WBS", VTS_COL_TASK_NAME, "BuildTaskNameByIdFromWbs_Live")

    arr = tblWBS.DataBodyRange.value

    For r = 1 To UBound(arr, 1)
        idVal = Trim$(CStr(arr(r, mapWBS(VTS_COL_ID))))
        If idVal <> "" Then d(idVal) = arr(r, mapWBS(VTS_COL_TASK_NAME))
    Next r

    Set BuildTaskNameByIdFromWbs_Live = d

End Function

' Indexe le texte des prédécesseurs WBS de CALC par identifiant pour sa reprise dans la table de simulation.
Public Function BuildCalcByIdMap_Live(ByVal tblCalc As ListObject, ByVal mapCalc As Object) As Object

    Dim d As Object
    Dim arr As Variant
    Dim r As Long
    Dim idVal As String
    Dim colId As Long
    Dim colPred As Long

    Set d = CreateObject("Scripting.Dictionary")

    colId = RequireMapColumn_GanttLive(mapCalc, "tbl_CALC", "ID", "BuildCalcByIdMap_Live")
    colPred = RequireMapColumn_GanttLive(mapCalc, "tbl_CALC", "Predecessors WBS", "BuildCalcByIdMap_Live")

    If tblCalc.DataBodyRange Is Nothing Then
        Set BuildCalcByIdMap_Live = d
        Exit Function
    End If

    arr = tblCalc.DataBodyRange.value

    For r = 1 To UBound(arr, 1)
        idVal = Trim$(CStr(arr(r, colId)))
        If idVal <> "" Then
            d(idVal) = Trim$(CStr(arr(r, colPred)))
        End If
    Next r

    Set BuildCalcByIdMap_Live = d

End Function

' Associe chaque identifiant WBS renseigné à son code WBS normalisé pour les rapprochements et messages de simulation.
Public Function BuildIdToWbsMapFromWBS_Live() As Object

    Dim d As Object
    Dim wsWBS As Worksheet
    Dim tblWBS As ListObject
    Dim mapWBS As Object
    Dim arr As Variant
    Dim r As Long
    Dim idVal As String
    Dim wbsVal As String

    Set d = CreateObject("Scripting.Dictionary")
    Set wsWBS = ThisWorkbook.Worksheets(WBS_SHEET)
    Set tblWBS = wsWBS.ListObjects(WBS_TABLE)

    If tblWBS.DataBodyRange Is Nothing Then
        Set BuildIdToWbsMapFromWBS_Live = d
        Exit Function
    End If

    Set mapWBS = CanonicalIdentity_BuildColumnMap(tblWBS)
    arr = tblWBS.DataBodyRange.value

    For r = 1 To UBound(arr, 1)
        idVal = Trim$(CStr(arr(r, mapWBS(VTS_COL_ID))))
        wbsVal = NormalizeWBS(CStr(arr(r, mapWBS(VTS_COL_WBS))))

        If idVal <> "" And wbsVal <> "" Then
            d(idVal) = wbsVal
        End If
    Next r

    Set BuildIdToWbsMapFromWBS_Live = d

End Function

' Charge les liens canoniques FS, SS et FF avec décalage, développe les prédécesseurs récapitulatifs vers leurs feuilles et signale les extrémités ou types non exploitables.
Private Function BuildLivePredsFromLogicLinks_FS_SS_FF_WithLagAndType( _
    ByVal validIds As Object, _
    ByVal predsById As Object, _
    ByVal childrenById As Object, _
    ByVal directChildrenById As Object, _
    ByVal predLagBySuccPred As Object, _
    ByVal predTypeBySuccPred As Object, _
    ByVal structuralErrors As Object, _
    ByVal errMissingPred As Object, _
    ByVal errUnsupportedLinkType As Object, _
    ByRef hasStructureError As Boolean) As Boolean

    Dim network As clsParsedPlanningNetwork
    Dim link As clsParsedPlanningLink
    Dim r As Long
    Dim succId As String
    Dim predId As String
    Dim linkType As String
    Dim linkKey As String
    Dim expandedLeafPreds As Collection
    Dim leafPredId As Variant

    BuildLivePredsFromLogicLinks_FS_SS_FF_WithLagAndType = False

    On Error GoTo SafeExit

    Set network = ParsedPlanningNetwork_LoadCanonical()

    If Not network.HasColumn("Succ ID") Then
        hasStructureError = True
        Exit Function
    End If

    If Not network.HasColumn("Pred ID") Then
        hasStructureError = True
        Exit Function
    End If

    If Not network.HasColumn("Link Type") Then
        hasStructureError = True
        Exit Function
    End If

    If Not network.HasColumn("Lag") Then
        hasStructureError = True
        Exit Function
    End If

    If network.Count = 0 Then
        BuildLivePredsFromLogicLinks_FS_SS_FF_WithLagAndType = True
        Exit Function
    End If

    For r = 1 To network.Count

        Set link = network.Item(r)
        succId = link.SuccId
        predId = link.PredId
        linkType = link.LinkType

        If succId = "" Then GoTo NextLinkRow
        If Not validIds.Exists(succId) Then GoTo NextLinkRow

        If predId = "" Then
            structuralErrors(succId) = True
            errMissingPred(succId) = True
            hasStructureError = True
            GoTo NextLinkRow
        End If

        If linkType <> "FS" And linkType <> "SS" And linkType <> "FF" Then
            structuralErrors(succId) = True
            errUnsupportedLinkType(succId) = True
            hasStructureError = True
            GoTo NextLinkRow
        End If

        If Not predsById.Exists(predId) Then
            structuralErrors(succId) = True
            errMissingPred(succId) = True
            hasStructureError = True
            GoTo NextLinkRow
        End If

        Set expandedLeafPreds = GetLiveLeafDescendantsFromHierarchy(predId, directChildrenById, validIds)

        If expandedLeafPreds Is Nothing Then
            structuralErrors(succId) = True
            errMissingPred(succId) = True
            hasStructureError = True
            GoTo NextLinkRow
        End If

        If expandedLeafPreds.Count = 0 Then
            structuralErrors(succId) = True
            errMissingPred(succId) = True
            hasStructureError = True
            GoTo NextLinkRow
        End If

        For Each leafPredId In expandedLeafPreds

            predsById(succId).Add CStr(leafPredId)
            childrenById(CStr(leafPredId)).Add succId

            linkKey = succId & "|" & CStr(leafPredId)
            predLagBySuccPred(linkKey) = link.Lag
            predTypeBySuccPred(linkKey) = linkType

        Next leafPredId

NextLinkRow:
    Next r

    BuildLivePredsFromLogicLinks_FS_SS_FF_WithLagAndType = True
    Exit Function

SafeExit:
    BuildLivePredsFromLogicLinks_FS_SS_FF_WithLagAndType = False

End Function

' Parcourt récursivement la hiérarchie pour obtenir les feuilles admissibles d'un prédécesseur, ou retourne directement son identifiant s'il est déjà une feuille.
Private Function GetLiveLeafDescendantsFromHierarchy( _
    ByVal startId As String, _
    ByVal directChildrenById As Object, _
    ByVal validIds As Object) As Collection

    Dim result As Collection
    Dim childId As Variant
    Dim childLeafs As Collection
    Dim leafId As Variant

    Set result = New Collection

    If validIds.Exists(startId) Then
        result.Add startId
        Set GetLiveLeafDescendantsFromHierarchy = result
        Exit Function
    End If

    If Not directChildrenById.Exists(startId) Then
        Set GetLiveLeafDescendantsFromHierarchy = result
        Exit Function
    End If

    If directChildrenById(startId).Count = 0 Then
        Set GetLiveLeafDescendantsFromHierarchy = result
        Exit Function
    End If

    For Each childId In directChildrenById(startId)

        Set childLeafs = GetLiveLeafDescendantsFromHierarchy(CStr(childId), directChildrenById, validIds)

        If Not childLeafs Is Nothing Then
            For Each leafId In childLeafs
                result.Add CStr(leafId)
            Next leafId
        End If

    Next childId

    Set GetLiveLeafDescendantsFromHierarchy = result

End Function

' Charge par identifiant les dates réelles, prévisionnelles et de référence, l'avancement et le calendrier bruts pour reconstruire les entrées du calcul simulé.
Public Function BuildRawWbsSourceById_Live() As Object

    Dim d As Object
    Dim wsWBS As Worksheet
    Dim tblWBS As ListObject
    Dim mapWBS As Object
    Dim arr As Variant
    Dim r As Long
    Dim idVal As String

    Set d = CreateObject("Scripting.Dictionary")
    Set wsWBS = ThisWorkbook.Worksheets(WBS_SHEET)
    Set tblWBS = wsWBS.ListObjects(WBS_TABLE)

    If tblWBS.DataBodyRange Is Nothing Then
        Set BuildRawWbsSourceById_Live = d
        Exit Function
    End If

    Set mapWBS = CanonicalIdentity_BuildColumnMap(tblWBS)
    arr = tblWBS.DataBodyRange.value

    For r = 1 To UBound(arr, 1)
        idVal = Trim$(CStr(arr(r, mapWBS(VTS_COL_ID))))

        If idVal <> "" Then
            d(idVal) = Array( _
                GetCellValue(arr(r, mapWBS(VTS_COL_ACTUAL_START))), _
                GetCellValue(arr(r, mapWBS(VTS_COL_ACTUAL_FINISH))), _
                GetCellValue(arr(r, mapWBS(VTS_COL_FORECAST_START))), _
                GetCellValue(arr(r, mapWBS(VTS_COL_FORECAST_FINISH))), _
                GetCellValue(arr(r, mapWBS(VTS_COL_BASELINE_START))), _
                GetCellValue(arr(r, mapWBS(VTS_COL_BASELINE_DURATION))), _
                GetCellValue(arr(r, mapWBS(VTS_COL_PROGRESS_PERCENT))), _
                NormalizeCalendarType(arr(r, mapWBS(VTS_COL_CAL))) _
            )
        End If
    Next r

    Set BuildRawWbsSourceById_Live = d

End Function
