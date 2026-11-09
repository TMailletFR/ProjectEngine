Attribute VB_Name = "mod_CalcIncremental"
Option Explicit

' Nom et mission : mod_CalcIncremental détermine quelles tâches et quels récapitulatifs nécessitent une nouvelle projection du calcul.
' Responsabilité : compare les signatures CALC à l'état précédent et étend les changements aux successeurs puis aux parents à récapituler.
' Entrées : CALC courant, signatures et ancienne hiérarchie lues auprès de CalcState, relations de dépendances et hiérarchie courantes.
' Sorties : ensembles d'identifiants changés ou impactés et demande explicite de recalcul complet si le contexte précédent n'est pas fiable.
' Interactions : confie la sérialisation des entrées à IncrementalSignature et l'état de référence à CalcState ; fournit le périmètre aux consommateurs du calcul incrémental.
' Limites : ne calcule ni les dates ni le rendu Gantt ; les parcours de parents supposent une hiérarchie valide et les anciens helpers locaux ne sont pas l'autorité de signature courante.


'===============================================================================
' DOMAINE / DOMAIN : Calculation / Data Sync
'
' FR
' Compare les signatures courantes a CALC_STATE et construit le scope de recalcul incremental.
' Ne doit pas contourner les contrats publics des autres domaines.
'
' EN
' Compares current signatures with CALC_STATE and builds the incremental recalculation scope.
' Must not bypass public contracts owned by other domains.
'
' CONTRATS / CONTRACTS : Get_Changed_TaskIds, Build_Impacted_TaskIds
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


Private Const CALC_SHEET_NAME_INC As String = "CALC"
Private Const CALC_TABLE_NAME_INC As String = "tbl_CALC"

' Compare les entrées CALC à leurs signatures précédentes et inclut les tâches supprimées avec leur premier ancêtre survivant ; demande un recalcul complet si l'état antérieur ou la lecture n'est pas fiable.
Public Function Get_Changed_TaskIds(ByRef forceFullRecalc As Boolean) As Object

    Dim perfScope As clsPerfScope
    Dim wsCalc As Worksheet
    Dim tblCalc As ListObject
    Dim mapCalc As Object
    Dim arrCalc As Variant
    Dim stateSigById As Object
    Dim stateRunStatus As String
    Dim changedIds As Object
    Dim r As Long
    Dim idVal As String
    Dim currentSig As String
    Dim currentIds As Object
    Dim previousParents As Object
    Dim previousId As Variant
    Dim ancestorId As String
    Dim visited As Object

    Set perfScope = Profiler_BeginScope("Get_Changed_TaskIds", "Incremental")
    Set changedIds = CreateObject("Scripting.Dictionary")
    forceFullRecalc = False

    On Error GoTo ForceFull
    Set wsCalc = ThisWorkbook.Worksheets(CALC_SHEET_NAME_INC)
    Set tblCalc = wsCalc.ListObjects(CALC_TABLE_NAME_INC)

    If tblCalc Is Nothing Then GoTo ForceFull
    If tblCalc.DataBodyRange Is Nothing Then
        Debug.Print "INCREMENTAL CHECK - tbl_CALC empty: no changed task"
        Set Get_Changed_TaskIds = changedIds
        Exit Function
    End If

    Set mapCalc = CanonicalIdentity_BuildColumnMap(tblCalc)
    ValidateIncrementalCalcColumns mapCalc
    arrCalc = tblCalc.DataBodyRange.value
    Set previousParents = CreateObject("Scripting.Dictionary")
    Set currentIds = CreateObject("Scripting.Dictionary")
    Set stateSigById = CalcState_GetSignatureByIdMap(previousParents)
    stateRunStatus = CalcState_GetRunStatus()

    If stateSigById.Count = 0 Then GoTo ForceFull
    If UCase$(Trim$(stateRunStatus)) <> "OK" Then GoTo ForceFull

    For r = 1 To UBound(arrCalc, 1)
        idVal = Trim$(CStr(arrCalc(r, mapCalc("ID"))))
        If idVal = "" Then GoTo NextRow
        currentIds(idVal) = True
        currentSig = IncrementalSignature_BuildRow(arrCalc, r, mapCalc)
        If Not stateSigById.Exists(idVal) Then
            changedIds(idVal) = True
        ElseIf CStr(stateSigById(idVal)) <> currentSig Then
            changedIds(idVal) = True
        End If
NextRow:
    Next r

    ' Removed tasks must invalidate their nearest surviving roll-up ancestor.
    ' Follow the previous hierarchy when several generations were removed.
    For Each previousId In stateSigById.Keys
        If Not currentIds.Exists(CStr(previousId)) Then
            changedIds(CStr(previousId)) = True
            ancestorId = CStr(previousId)
            Set visited = CreateObject("Scripting.Dictionary")
            Do While previousParents.Exists(ancestorId)
                If visited.Exists(ancestorId) Then GoTo ForceFull
                visited(ancestorId) = True
                ancestorId = CStr(previousParents(ancestorId))
                If ancestorId = "" Then Exit Do
                If currentIds.Exists(ancestorId) Then
                    changedIds(ancestorId) = True
                    Exit Do
                End If
            Loop
        End If
    Next previousId

    Debug.Print "INCREMENTAL CHECK - changed tasks count: " & changedIds.Count
    Set Get_Changed_TaskIds = changedIds
    Exit Function

ForceFull:
    Debug.Print "INCREMENTAL CHECK - FULL FORCED: " & Err.Description
    forceFullRecalc = True
    Set changedIds = CreateObject("Scripting.Dictionary")
    Set Get_Changed_TaskIds = changedIds

End Function

' Vérifie toutes les colonnes du contrat de signature partagé avant la détection des changements.
Private Sub ValidateIncrementalCalcColumns(ByVal mapCalc As Object)

    Dim requiredCols As Variant
    Dim c As Variant

    requiredCols = IncrementalSignature_RequiredColumns()

    For Each c In requiredCols
        If Not mapCalc.Exists(CStr(c)) Then
            Err.Raise vbObjectError + 9201, _
                "ValidateIncrementalCalcColumns", _
                PlanningMessageText_Format("DIAG.TECH.MISSING_REQUIRED_COLUMN", _
                    TextCatalog_Arguments("Table", "tbl_CALC", "Column", CStr(c)), _
                    TextCatalog_Arguments("Table", "tbl_CALC", "Column", CStr(c)))
        End If
    Next c

End Sub

' Lit un champ facultatif dans un tableau déjà chargé et renvoie une valeur vide si sa colonne manque.
Private Function GetArrVal_Incremental( _
    ByRef arr As Variant, _
    ByVal rowIdx As Long, _
    ByVal mapCol As Object, _
    ByVal colName As String) As Variant

    If Not mapCol.Exists(colName) Then
        GetArrVal_Incremental = Empty
        Exit Function
    End If

    GetArrVal_Incremental = arr(rowIdx, mapCol(colName))

End Function

' Prépare localement un ancien format de comparaison des valeurs, avec marqueur d'erreur et dates uniformisées ; la comparaison courante utilise IncrementalSignature_BuildRow.
Private Function NormalizeSignatureToken_Incremental(ByVal v As Variant) As String

    If isError(v) Then
        NormalizeSignatureToken_Incremental = "#ERR"
        Exit Function
    End If

    If IsEmpty(v) Then
        NormalizeSignatureToken_Incremental = ""
        Exit Function
    End If

    If VarType(v) = vbNull Then
        NormalizeSignatureToken_Incremental = ""
        Exit Function
    End If

    If Trim$(CStr(v)) = "" Then
        NormalizeSignatureToken_Incremental = ""
        Exit Function
    End If

    If IsDate(v) Then
        NormalizeSignatureToken_Incremental = Format$(CDate(v), "yyyy-mm-dd")
    Else
        NormalizeSignatureToken_Incremental = Trim$(CStr(v))
    End If

End Function

' Inclut les tâches modifiées, tous leurs successeurs accessibles et les parents des tâches retenues pour assurer le rafraîchissement des récapitulatifs.
Public Function Build_Impacted_TaskIds( _
    ByVal changedIds As Object, _
    ByVal childrenByPred As Object, _
    ByVal parentById As Object) As Object

    Dim perfScope As clsPerfScope

    Dim impactedIds As Object
    Dim idVal As Variant
    Dim snapshotKeys As Variant
    Dim i As Long

    Set perfScope = Profiler_BeginScope("Build_Impacted_TaskIds", "Network Scan")

    Set impactedIds = CreateObject("Scripting.Dictionary")

    If changedIds Is Nothing Then
        Set Build_Impacted_TaskIds = impactedIds
        Exit Function
    End If

    ' 1. Seed = changed tasks
    For Each idVal In changedIds.Keys
        impactedIds(CStr(idVal)) = True
    Next idVal

    ' 2. Add all downstream successors / descendants in the dependency network
    For Each idVal In changedIds.Keys
        AddDescendants_Incremental CStr(idVal), childrenByPred, impactedIds
    Next idVal

    ' 3. Add parents for roll-up refresh
    If impactedIds.Count > 0 Then
        snapshotKeys = impactedIds.Keys

        For i = LBound(snapshotKeys) To UBound(snapshotKeys)
            AddParents_Incremental CStr(snapshotKeys(i)), parentById, impactedIds
        Next i
    End If

    Set Build_Impacted_TaskIds = impactedIds

End Function

' Ajoute les successeurs accessibles par une pile en mémoire sans revisiter les identifiants déjà impactés ; ce helper attend un index de dépendances fourni.
Private Sub AddDescendants( _
    ByVal rootId As String, _
    ByVal childrenByPred As Object, _
    ByVal impactedIds As Object)

    Dim stack As Object
    Dim currentId As String
    Dim child As Variant

    Set stack = CreateObject("System.Collections.ArrayList")
    stack.Add rootId

    Do While stack.Count > 0

        currentId = CStr(stack.item(stack.Count - 1))
        stack.RemoveAt stack.Count - 1

        If childrenByPred.Exists(currentId) Then
            For Each child In childrenByPred(currentId)

                If Not impactedIds.Exists(CStr(child)) Then
                    impactedIds(CStr(child)) = True
                    stack.Add CStr(child)
                End If

            Next child
        End If

    Loop

End Sub

' Remonte les parents d'une tâche dans la hiérarchie fournie pour les inclure dans les récapitulations à actualiser.
Private Sub AddParents( _
    ByVal startId As String, _
    ByVal parentById As Object, _
    ByVal impactedIds As Object)

    Dim currentId As String
    Dim parentId As String

    currentId = startId

    Do While parentById.Exists(currentId)

        parentId = CStr(parentById(currentId))
        If parentId = "" Then Exit Do

        If Not impactedIds.Exists(parentId) Then
            impactedIds(parentId) = True
        End If

        currentId = parentId

    Loop

End Sub

' Étend le périmètre aux successeurs par une file de travail, en évitant les doublons et en acceptant un index absent.
Private Sub AddDescendants_Incremental( _
    ByVal rootId As String, _
    ByVal childrenByPred As Object, _
    ByVal impactedIds As Object)

    Dim queue As Collection
    Dim currentId As String
    Dim child As Variant

    If childrenByPred Is Nothing Then Exit Sub

    Set queue = New Collection
    queue.Add rootId

    Do While queue.Count > 0

        currentId = CStr(queue(1))
        queue.Remove 1

        If childrenByPred.Exists(currentId) Then
            For Each child In childrenByPred(currentId)

                If Not impactedIds.Exists(CStr(child)) Then
                    impactedIds(CStr(child)) = True
                    queue.Add CStr(child)
                End If

            Next child
        End If

    Loop

End Sub

' Ajoute les ancêtres d'une tâche aux identifiants impactés et s'arrête sur un parent vide ; ne détecte pas les cycles hiérarchiques.
Private Sub AddParents_Incremental( _
    ByVal startId As String, _
    ByVal parentById As Object, _
    ByVal impactedIds As Object)

    Dim currentId As String
    Dim parentId As String

    If parentById Is Nothing Then Exit Sub

    currentId = startId

    Do While parentById.Exists(currentId)

        parentId = Trim$(CStr(parentById(currentId)))
        If parentId = "" Then Exit Do

        If Not impactedIds.Exists(parentId) Then
            impactedIds(parentId) = True
        End If

        currentId = parentId

    Loop

End Sub
