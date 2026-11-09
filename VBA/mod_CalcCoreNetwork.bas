Attribute VB_Name = "mod_CalcCoreNetwork"
Option Explicit

' Nom et mission : mod_CalcCoreNetwork prépare et parcourt les relations de tâches utilisées par le moteur de calcul.
' Responsabilité : représente les liens en mémoire, indexe tâches et enfants, ordonne les feuilles et propage les erreurs ou les dates récapitulatives.
' Entrées : tableau métier, correspondance des colonnes, identifiants de tâches et liens par successeur.
' Sorties : index de réseau, ordre de calcul, ensemble des tâches en erreur et dates récapitulatives modifiées dans le tableau fourni.
' Interactions : utilise les accès aux valeurs et règles de tâches du Core ainsi que le calendrier pour les durées récapitulatives.
' Limites : travaille sur les données reçues en mémoire ; ne lit ni les tables Excel ni les formes Gantt, et un tri incomplet doit être contrôlé par l'appelant.


' Crée le conteneur en mémoire qui regroupera les relations entrantes de chaque tâche successeur.
Public Function Core_CreateLinksBySucc() As Object
    Set Core_CreateLinksBySucc = CreateObject("Scripting.Dictionary")
End Function

' Prépare une relation avec prédécesseur, type, décalage et éventuelle origine récapitulative dans le format attendu par le Core.
Public Function Core_MakeLink( _
    ByVal predId As String, _
    ByVal linkType As String, _
    ByVal lagVal As Double, _
    Optional ByVal summarySourceId As String = "") As Variant

    Dim linkArr(0 To 3) As Variant

    linkArr(0) = Trim$(CStr(predId))
    linkArr(1) = UCase$(Trim$(CStr(linkType)))
    linkArr(2) = CDbl(lagVal)
    linkArr(3) = Trim$(CStr(summarySourceId))

    Core_MakeLink = linkArr

End Function

' Ajoute une relation au successeur concerné après nettoyage des identifiants, sans ajouter de lien lorsque l'une des extrémités manque.
Public Sub Core_AddLink( _
    ByVal linksBySuccId As Object, _
    ByVal succId As String, _
    ByVal predId As String, _
    ByVal linkType As String, _
    ByVal lagVal As Double, _
    Optional ByVal summarySourceId As String = "")

    Dim oneLink As Variant

    If linksBySuccId Is Nothing Then Exit Sub

    succId = Trim$(CStr(succId))
    predId = Trim$(CStr(predId))
    summarySourceId = Trim$(CStr(summarySourceId))

    If succId = "" Then Exit Sub
    If predId = "" Then Exit Sub

    If Not linksBySuccId.Exists(succId) Then
        Set linksBySuccId(succId) = New Collection
    End If

    oneLink = Core_MakeLink(predId, linkType, lagVal, summarySourceId)
    linksBySuccId(succId).Add oneLink

End Sub

' Extrait l'identifiant du prédécesseur d'une relation au format Core.
Public Function Core_GetLinkPredId(ByRef oneLink As Variant) As String
    Core_GetLinkPredId = Trim$(CStr(oneLink(0)))
End Function

' Fournit le type de relation normalisé pour interpréter les contraintes entre dates de tâches.
Public Function Core_GetLinkType(ByRef oneLink As Variant) As String
    Core_GetLinkType = UCase$(Trim$(CStr(oneLink(1))))
End Function

' Extrait le décalage numérique associé à une relation du Core.
Public Function Core_GetLinkLag(ByRef oneLink As Variant) As Double
    Core_GetLinkLag = CDbl(oneLink(2))
End Function

' Retrouve l'origine récapitulative facultative d'une relation, en acceptant les anciens liens qui ne possèdent pas ce champ.
Public Function Core_GetLinkSummarySourceId(ByRef oneLink As Variant) As String

    On Error GoTo SafeExit

    If IsArray(oneLink) Then
        If UBound(oneLink) >= 3 Then
            Core_GetLinkSummarySourceId = Trim$(CStr(oneLink(3)))
            Exit Function
        End If
    End If

SafeExit:
    Core_GetLinkSummarySourceId = ""

End Function

' Indexe les lignes métier par identifiant pour retrouver les tâches en mémoire sans recherche répétée dans le tableau.
Public Function Core_BuildRowById( _
    ByRef dataArr As Variant, _
    ByVal mapCol As Object) As Object

    Dim perfScope As clsPerfScope

    Dim rowById As Object
    Dim r As Long
    Dim idVal As String

    Set perfScope = Profiler_BeginScope("Core_BuildRowById", "Dictionary")

    Set rowById = CreateObject("Scripting.Dictionary")

    For r = LBound(dataArr, 1) To UBound(dataArr, 1)
        idVal = Trim$(CStr(Core_GetVal(dataArr, r, mapCol, "ID")))
        If idVal <> "" Then
            rowById(idVal) = r
        End If
    Next r

    Set Core_BuildRowById = rowById

End Function

' Recense les identifiants des lignes reconnues comme récapitulatives pour les distinguer des tâches feuilles.
Public Function Core_BuildParentIds( _
    ByRef dataArr As Variant, _
    ByVal mapCol As Object, _
    ByVal rowById As Object) As Object

    Dim perfScope As clsPerfScope

    Dim parentIds As Object
    Dim r As Long
    Dim idVal As String

    Set perfScope = Profiler_BeginScope("Core_BuildParentIds", "Dictionary")

    Set parentIds = CreateObject("Scripting.Dictionary")

    For r = LBound(dataArr, 1) To UBound(dataArr, 1)
        idVal = Trim$(CStr(Core_GetVal(dataArr, r, mapCol, "ID")))
        If idVal <> "" Then
            If Core_IsSummaryRow(dataArr, r, mapCol) Then
                parentIds(idVal) = True
            End If
        End If
    Next r

    Set Core_BuildParentIds = parentIds

End Function

' Associe à chaque tâche ses enfants hiérarchiques directs d'après ParentID, en ignorant les parents absents de l'index.
Public Function Core_BuildDirectChildrenById( _
    ByRef dataArr As Variant, _
    ByVal mapCol As Object, _
    ByVal rowById As Object) As Object

    Dim perfScope As clsPerfScope

    Dim directChildrenById As Object
    Dim r As Long
    Dim idVal As String
    Dim parentId As String
    Dim key As Variant

    Set perfScope = Profiler_BeginScope("Core_BuildDirectChildrenById", "Dictionary")

    Set directChildrenById = CreateObject("Scripting.Dictionary")

    For Each key In rowById.Keys
        Set directChildrenById(CStr(key)) = New Collection
    Next key

    For r = LBound(dataArr, 1) To UBound(dataArr, 1)
        idVal = Trim$(CStr(Core_GetVal(dataArr, r, mapCol, "ID")))
        parentId = Trim$(CStr(Core_GetVal(dataArr, r, mapCol, "ParentID")))

        If idVal <> "" And parentId <> "" Then
            If directChildrenById.Exists(parentId) Then
                directChildrenById(parentId).Add idVal
            End If
        End If
    Next r

    Set Core_BuildDirectChildrenById = directChildrenById

End Function

' Inverse les liens entrants pour retrouver les successeurs de chaque prédécesseur, notamment lors du tri et des propagations.
Public Function Core_BuildChildrenByPred( _
    ByVal rowById As Object, _
    ByVal linksBySuccId As Object) As Object

    Dim perfScope As clsPerfScope

    Dim childrenByPred As Object
    Dim anyId As Variant
    Dim succId As Variant
    Dim oneLink As Variant
    Dim predId As String

    Set perfScope = Profiler_BeginScope("Core_BuildChildrenByPred", "Dictionary")

    Set childrenByPred = CreateObject("Scripting.Dictionary")

    For Each anyId In rowById.Keys
        Set childrenByPred(CStr(anyId)) = New Collection
    Next anyId

    If linksBySuccId Is Nothing Then
        Set Core_BuildChildrenByPred = childrenByPred
        Exit Function
    End If

    For Each succId In linksBySuccId.Keys
        For Each oneLink In linksBySuccId(CStr(succId))
            predId = Core_GetLinkPredId(oneLink)
            If predId <> "" Then
                If childrenByPred.Exists(predId) Then
                    childrenByPred(predId).Add CStr(succId)
                End If
            End If
        Next oneLink
    Next succId

    Set Core_BuildChildrenByPred = childrenByPred

End Function

' Sélectionne les tâches de l'index qui ne figurent pas dans l'ensemble des récapitulatifs.
Public Function Core_BuildValidLeafIds( _
    ByVal rowById As Object, _
    ByVal parentIds As Object) As Object

    Dim perfScope As clsPerfScope

    Dim validIds As Object
    Dim idVal As Variant

    Set perfScope = Profiler_BeginScope("Core_BuildValidLeafIds", "Dictionary")

    Set validIds = CreateObject("Scripting.Dictionary")

    For Each idVal In rowById.Keys
        If parentIds Is Nothing Then
            validIds(CStr(idVal)) = True
        ElseIf Not parentIds.Exists(CStr(idVal)) Then
            validIds(CStr(idVal)) = True
        End If
    Next idVal

    Set Core_BuildValidLeafIds = validIds

End Function

' Compte les relations entrantes entre tâches admissibles pour déterminer lesquelles peuvent être calculées en premier.
Public Function Core_BuildIndegree( _
    ByVal validIds As Object, _
    ByVal linksBySuccId As Object) As Object

    Dim perfScope As clsPerfScope

    Dim indegree As Object
    Dim idVal As Variant
    Dim succId As Variant
    Dim oneLink As Variant
    Dim predId As String

    Set perfScope = Profiler_BeginScope("Core_BuildIndegree", "Dictionary")

    Set indegree = CreateObject("Scripting.Dictionary")

    For Each idVal In validIds.Keys
        indegree(CStr(idVal)) = 0
    Next idVal

    If linksBySuccId Is Nothing Then
        Set Core_BuildIndegree = indegree
        Exit Function
    End If

    For Each succId In linksBySuccId.Keys
        If validIds.Exists(CStr(succId)) Then
            For Each oneLink In linksBySuccId(CStr(succId))
                predId = Core_GetLinkPredId(oneLink)
                If predId <> "" Then
                    If validIds.Exists(predId) Then
                        indegree(CStr(succId)) = CLng(indegree(CStr(succId))) + 1
                    End If
                End If
            Next oneLink
        End If
    Next succId

    Set Core_BuildIndegree = indegree

End Function

' Ordonne les tâches feuilles après leurs prédécesseurs en consommant les compteurs entrants fournis ; un cycle peut laisser un ordre incomplet.
Public Function Core_TopoSortLeafNetwork( _
    ByVal validIds As Object, _
    ByVal childrenByPred As Object, _
    ByVal indegree As Object) As Collection

    Dim perfScope As clsPerfScope

    Dim q As Collection
    Dim topoOrder As Collection
    Dim currentId As Variant
    Dim childId As Variant
    Dim key As Variant

    Set perfScope = Profiler_BeginScope("Core_TopoSortLeafNetwork", "Network Sort")

    Set q = New Collection
    Set topoOrder = New Collection

    For Each key In validIds.Keys
        If CLng(indegree(CStr(key))) = 0 Then
            q.Add CStr(key)
        End If
    Next key

    Do While q.Count > 0
        currentId = q(1)
        q.Remove 1
        topoOrder.Add CStr(currentId)

        If childrenByPred.Exists(CStr(currentId)) Then
            For Each childId In childrenByPred(CStr(currentId))
                If validIds.Exists(CStr(childId)) Then
                    indegree(CStr(childId)) = CLng(indegree(CStr(childId))) - 1
                    If CLng(indegree(CStr(childId))) = 0 Then
                        q.Add CStr(childId)
                    End If
                End If
            Next childId
        End If
    Loop

    Set Core_TopoSortLeafNetwork = topoOrder

End Function

' Détecte l'absence d'ordre ou un nombre de tâches ordonnées différent du réseau attendu, sans identifier lui-même la cause du blocage.
Public Function Core_HasTopoFailure( _
    ByVal topoOrder As Collection, _
    ByVal validIds As Object) As Boolean

    If topoOrder Is Nothing Then
        Core_HasTopoFailure = True
        Exit Function
    End If

    Core_HasTopoFailure = (topoOrder.Count <> validIds.Count)

End Function

' Marque une tâche et tous ses successeurs accessibles comme touchés par une erreur, sans revisiter ceux déjà signalés.
Public Sub Core_PropagateErrorToChildren( _
    ByVal startId As String, _
    ByVal childrenByPred As Object, _
    ByVal errorDict As Object)

    Dim q As Collection
    Dim currentId As Variant
    Dim childId As Variant

    If errorDict Is Nothing Then Exit Sub
    If childrenByPred Is Nothing Then Exit Sub

    Set q = New Collection
    q.Add CStr(startId)
    errorDict(CStr(startId)) = True

    Do While q.Count > 0
        currentId = q(1)
        q.Remove 1

        If childrenByPred.Exists(CStr(currentId)) Then
            For Each childId In childrenByPred(CStr(currentId))
                If Not errorDict.Exists(CStr(childId)) Then
                    errorDict(CStr(childId)) = True
                    q.Add CStr(childId)
                End If
            Next childId
        End If
    Loop

End Sub

' Remonte les dates extrêmes des enfants vers les récapitulatifs en plusieurs passes jusqu'à stabilisation ou limite, avec durée adaptée au calendrier du parent.
Public Sub Core_RollupSummaryDates( _
    ByRef dataArr As Variant, _
    ByVal mapCol As Object, _
    ByVal rowById As Object, _
    ByVal directChildrenById As Object, _
    ByVal parentIds As Object)

    Dim perfScope As clsPerfScope

    Dim changed As Boolean
    Dim passCount As Long
    Dim maxPass As Long

    Dim parentId As Variant
    Dim childId As Variant
    Dim rowIdx As Long
    Dim childRow As Long

    Dim minStart As Variant
    Dim maxFinish As Variant
    Dim childStart As Variant
    Dim childFinish As Variant
    Dim hasChildData As Boolean

    Set perfScope = Profiler_BeginScope("Core_RollupSummaryDates", "Core Rollup")

    maxPass = rowById.Count
    passCount = 0

    Do
        changed = False
        passCount = passCount + 1

        For Each parentId In parentIds.Keys

            If rowById.Exists(CStr(parentId)) Then
                rowIdx = CLng(rowById(CStr(parentId)))
                minStart = Empty
                maxFinish = Empty
                hasChildData = False

                If directChildrenById.Exists(CStr(parentId)) Then
                    For Each childId In directChildrenById(CStr(parentId))
                        If rowById.Exists(CStr(childId)) Then
                            childRow = CLng(rowById(CStr(childId)))
                            childStart = Core_GetVal(dataArr, childRow, mapCol, "Calculated Start")
                            childFinish = Core_GetVal(dataArr, childRow, mapCol, "Calculated Finish")

                            If HasValue(childStart) And HasValue(childFinish) Then
                                If Not hasChildData Then
                                    minStart = childStart
                                    maxFinish = childFinish
                                    hasChildData = True
                                Else
                                    minStart = Core_MinDateIfBoth(minStart, childStart)
                                    maxFinish = Core_MaxDateIfBoth(maxFinish, childFinish)
                                End If
                            End If
                        End If
                    Next childId
                End If

                If hasChildData Then
                    If CStr(Core_GetVal(dataArr, rowIdx, mapCol, "Calculated Start")) <> CStr(minStart) _
                    Or CStr(Core_GetVal(dataArr, rowIdx, mapCol, "Calculated Finish")) <> CStr(maxFinish) Then
                        Core_SetCalcTriplet dataArr, rowIdx, mapCol, minStart, maxFinish, _
                            NormalizeCalendarType(Core_GetVal(dataArr, rowIdx, mapCol, "Cal"))
                        changed = True
                    End If
                End If
            End If

        Next parentId

    Loop While changed And passCount <= maxPass

End Sub


