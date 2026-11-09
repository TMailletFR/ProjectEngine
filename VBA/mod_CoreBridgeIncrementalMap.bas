Attribute VB_Name = "mod_CoreBridgeIncrementalMap"
Option Explicit

' Nom et mission : mod_CoreBridgeIncrementalMap construit les relations nécessaires pour délimiter un recalcul incrémental.
' Responsabilité : dériver les prédécesseurs, successeurs et parents à partir des données préparées, puis étendre les ID modifiés à leurs successeurs logiques.
' Entrées : lignes CALC indexées par ID, tableau de données et liens déjà développés par successeur.
' Sorties : dictionnaires de collections de relations, parents par ID et ensemble des tâches potentiellement touchées.
' Interactions : les préparateurs du pont Core fournissent les données ; les accès communs aux liens donnent les prédécesseurs ; les appelants utilisent ces cartes pour leur périmètre de travail.
' Limites : ne recalcule pas de date et ne valide pas le réseau ; les descendants parcourus par Get_Impacted_Descendants sont les successeurs logiques, pas les enfants WBS.


' Prépare une collection de prédécesseurs pour chaque ID connu, puis l'alimente depuis les liens développés en conservant les occurrences reçues.
Public Function BuildPredsBySucc_FromExpandedLinks( _
    ByVal rowById As Object, _
    ByVal linksBySuccId As Object) As Object

    Dim predsBySucc As Object
    Dim anyId As Variant
    Dim succId As Variant
    Dim oneLink As Variant
    Dim predId As String

    Set predsBySucc = CreateObject("Scripting.Dictionary")

    For Each anyId In rowById.Keys
        Set predsBySucc(CStr(anyId)) = New Collection
    Next anyId

    If linksBySuccId Is Nothing Then
        Set BuildPredsBySucc_FromExpandedLinks = predsBySucc
        Exit Function
    End If

    For Each succId In linksBySuccId.Keys
        If Not predsBySucc.Exists(CStr(succId)) Then
            Set predsBySucc(CStr(succId)) = New Collection
        End If

        For Each oneLink In linksBySuccId(CStr(succId))
            predId = Core_GetLinkPredId(oneLink)
            If predId <> "" Then
                predsBySucc(CStr(succId)).Add CStr(predId)
            End If
        Next oneLink
    Next succId

    Set BuildPredsBySucc_FromExpandedLinks = predsBySucc

End Function

' Extrait les ParentID non vides des lignes CALC connues pour rendre la parenté hiérarchique accessible par ID.
Public Function BuildParentByIdMap_FromCalc( _
    ByRef dataArr As Variant, _
    ByVal mapCalc As Object, _
    ByVal rowById As Object) As Object

    Dim perfScope As clsPerfScope

    Dim parentById As Object
    Dim idKey As Variant
    Dim rowIdx As Long
    Dim parentId As String

    Set perfScope = Profiler_BeginScope("BuildParentByIdMap_FromCalc", "Network Build")

    Set parentById = CreateObject("Scripting.Dictionary")

    If Not mapCalc.Exists("ParentID") Then
        Set BuildParentByIdMap_FromCalc = parentById
        Exit Function
    End If

    For Each idKey In rowById.Keys
        rowIdx = CLng(rowById(CStr(idKey)))
        parentId = Trim$(CStr(dataArr(rowIdx, mapCalc("ParentID"))))

        If parentId <> "" Then
            parentById(CStr(idKey)) = parentId
        End If
    Next idKey

    Set BuildParentByIdMap_FromCalc = parentById

End Function

' Inverse les liens par successeur en collections de successeurs par prédécesseur pour parcourir les effets d'un changement.
Public Function Build_Successor_Map(ByVal linksBySuccId As Object) As Object

    Dim perfScope As clsPerfScope

    Dim succByPred As Object
    Dim succId As Variant
    Dim oneLink As Variant
    Dim predId As String

    Set perfScope = Profiler_BeginScope("Build_Successor_Map", "Network Build")

    Set succByPred = CreateObject("Scripting.Dictionary")

    If linksBySuccId Is Nothing Then
        Set Build_Successor_Map = succByPred
        Exit Function
    End If

    For Each succId In linksBySuccId.Keys

        For Each oneLink In linksBySuccId(CStr(succId))

            predId = Core_GetLinkPredId(oneLink)

            If predId <> "" Then
                If Not succByPred.Exists(predId) Then
                    Set succByPred(predId) = New Collection
                End If

                succByPred(predId).Add CStr(succId)
            End If

        Next oneLink

    Next succId

    Set Build_Successor_Map = succByPred

End Function

' Étend les ID modifiés à tous leurs successeurs accessibles par parcours en file, en conservant les ID de départ et en évitant les revisites.
Public Function Get_Impacted_Descendants( _
    ByVal changedIds As Object, _
    ByVal succByPred As Object) As Object

    Dim impacted As Object
    Dim queue As Collection
    Dim idVal As Variant
    Dim currentId As String
    Dim succId As Variant

    Set impacted = CreateObject("Scripting.Dictionary")
    Set queue = New Collection

    If changedIds Is Nothing Then
        Set Get_Impacted_Descendants = impacted
        Exit Function
    End If

    For Each idVal In changedIds.Keys
        impacted(CStr(idVal)) = True
        queue.Add CStr(idVal)
    Next idVal

    Do While queue.Count > 0

        currentId = CStr(queue(1))
        queue.Remove 1

        If Not succByPred Is Nothing Then
            If succByPred.Exists(currentId) Then

                For Each succId In succByPred(currentId)

                    If Not impacted.Exists(CStr(succId)) Then
                        impacted(CStr(succId)) = True
                        queue.Add CStr(succId)
                    End If

                Next succId

            End If
        End If

    Loop

    Set Get_Impacted_Descendants = impacted

End Function


