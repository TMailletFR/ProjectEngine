Attribute VB_Name = "mod_CoreDiagnostics"
Option Explicit

' Nom et mission : mod_CoreDiagnostics conserve des diagnostics de calcul structurés et rattachés aux tâches.
' Responsabilité : enregistre sans doublon codes, arguments, classification racine ou héritée, famille et éventuels détails spécialisés.
' Entrées : dictionnaire de diagnostics détenu par l'appelant, ID de tâche, codes et informations de contraintes ou de propagation.
' Sorties : collections consultables par tâche et recherches par code, famille ou classification.
' Interactions : le moteur de calcul alimente ces diagnostics ; CoreBridge les exploite pour distinguer les causes racines des erreurs transmises.
' Limites : ne produit pas la console et ne déduit pas les erreurs à partir de leur texte ; les objets d'arguments et détails conservés ne sont pas copiés.


'===============================================================================
' Structured Core diagnostic records. Run_Calc_Core remains the sole producer
' and lifecycle owner; this module only stores, queries and serializes its facts.
'===============================================================================


' Ajoute le diagnostic d'une tâche si sa signature n'existe pas déjà, en conservant ses arguments et son détail spécialisé éventuels.
Public Sub CoreDiagnostics_Record( _
    ByVal coreDiagnostics As Object, _
    ByVal taskId As String, _
    ByVal diagnosticCode As String, _
    Optional ByVal diagnosticArguments As Object = Nothing, _
    Optional ByVal classification As String = "ROOT", _
    Optional ByVal relatedObjectId As String = "", _
    Optional ByVal family As String = "CORE", _
    Optional ByVal specializedPayload As Object = Nothing)

    Dim records As Collection
    Dim record As Object
    Dim existing As Variant
    Dim signature As String

    If coreDiagnostics Is Nothing Then Exit Sub
    If Trim$(taskId) = "" Or Trim$(diagnosticCode) = "" Then Exit Sub

    If coreDiagnostics.Exists(CStr(taskId)) Then
        Set records = coreDiagnostics(CStr(taskId))
    Else
        Set records = New Collection
        coreDiagnostics.Add CStr(taskId), records
    End If

    signature = CoreDiagnostics_RecordSignature(diagnosticCode, diagnosticArguments, _
        classification, relatedObjectId, family)
    For Each existing In records
        If IsObject(existing) Then
            If CStr(existing("Signature")) = signature Then Exit Sub
        End If
    Next existing

    Set record = CreateObject("Scripting.Dictionary")
    record("Code") = UCase$(Trim$(diagnosticCode))
    record("Classification") = UCase$(Trim$(classification))
    record("RelatedObjectID") = Trim$(relatedObjectId)
    record("Family") = UCase$(Trim$(family))
    record("Signature") = signature
    If Not diagnosticArguments Is Nothing Then Set record("Arguments") = diagnosticArguments
    If Not specializedPayload Is Nothing Then Set record("Payload") = specializedPayload
    records.Add record

End Sub


' Efface les diagnostics des tâches à recalculer, ou tous les diagnostics lorsque le périmètre fourni est Nothing.
Public Sub CoreDiagnostics_ClearScope(ByVal coreDiagnostics As Object, ByVal recalcScope As Object)

    Dim taskId As Variant

    If coreDiagnostics Is Nothing Then Exit Sub
    If recalcScope Is Nothing Then
        coreDiagnostics.RemoveAll
        Exit Sub
    End If
    For Each taskId In recalcScope.Keys
        If coreDiagnostics.Exists(CStr(taskId)) Then coreDiagnostics.Remove CStr(taskId)
    Next taskId

End Sub


' Intègre les contraintes comme causes racines et les blocages propagés comme erreurs héritées avec leur tâche d'origine.
Public Sub CoreDiagnostics_MergeSpecialized( _
    ByVal coreDiagnostics As Object, _
    ByVal constraintDiagnostics As Object, _
    ByVal cascadeDiagnostics As Object)

    Dim key As Variant
    Dim diag As Object
    Dim args As Object
    Dim rootErrorId As String

    If coreDiagnostics Is Nothing Then Exit Sub

    If Not constraintDiagnostics Is Nothing Then
        For Each key In constraintDiagnostics.Keys
            If IsObject(constraintDiagnostics(CStr(key))) Then
                Set diag = constraintDiagnostics(CStr(key))
                If diag.Exists("Code") Then
                    CoreDiagnostics_Record coreDiagnostics, CStr(key), CStr(diag("Code")), _
                        Nothing, "ROOT", vbNullString, "CONSTRAINT", diag
                End If
            End If
        Next key
    End If

    If Not cascadeDiagnostics Is Nothing Then
        For Each key In cascadeDiagnostics.Keys
            If IsObject(cascadeDiagnostics(CStr(key))) Then
                Set diag = cascadeDiagnostics(CStr(key))
                Set args = CreateObject("Scripting.Dictionary")
                rootErrorId = vbNullString
                If diag.Exists("RootErrorID") Then
                    rootErrorId = CStr(diag("RootErrorID"))
                    args("RootErrorID") = rootErrorId
                End If
                If diag.Exists("ParentPropagatedFrom") Then _
                    args("ParentID") = CStr(diag("ParentPropagatedFrom"))
                CoreDiagnostics_Record coreDiagnostics, CStr(key), _
                    "CORE.ERROR.BLOCKED_PREDECESSOR_CHAIN", args, "INHERITED", _
                    rootErrorId, "CASCADE", diag
            End If
        Next key
    End If

End Sub


' Retrouve la collection réelle des diagnostics d'une tâche, ou Nothing si elle n'en possède pas.
Public Function CoreDiagnostics_ForTask(ByVal coreDiagnostics As Object, ByVal taskId As String) As Collection

    If coreDiagnostics Is Nothing Then Exit Function
    If Not coreDiagnostics.Exists(CStr(taskId)) Then Exit Function
    Set CoreDiagnostics_ForTask = coreDiagnostics(CStr(taskId))

End Function


' Recherche un code précis parmi les diagnostics d'une tâche sans dépendre de la formulation affichée.
Public Function CoreDiagnostics_TaskHasCode( _
    ByVal coreDiagnostics As Object, _
    ByVal taskId As String, _
    ByVal diagnosticCode As String) As Boolean

    Dim records As Collection
    Dim record As Variant

    Set records = CoreDiagnostics_ForTask(coreDiagnostics, taskId)
    If records Is Nothing Then Exit Function
    For Each record In records
        If IsObject(record) Then
            If StrComp(CStr(record("Code")), diagnosticCode, vbTextCompare) = 0 Then
                CoreDiagnostics_TaskHasCode = True
                Exit Function
            End If
        End If
    Next record

End Function


' Vérifie si la tâche possède au moins un diagnostic de la famille demandée, par exemple contrainte ou cascade.
Public Function CoreDiagnostics_TaskHasFamily( _
    ByVal coreDiagnostics As Object, _
    ByVal taskId As String, _
    ByVal family As String) As Boolean

    Dim records As Collection
    Dim record As Variant

    Set records = CoreDiagnostics_ForTask(coreDiagnostics, taskId)
    If records Is Nothing Then Exit Function
    For Each record In records
        If IsObject(record) Then
            If StrComp(CStr(record("Family")), family, vbTextCompare) = 0 Then
                CoreDiagnostics_TaskHasFamily = True
                Exit Function
            End If
        End If
    Next record

End Function


' Vérifie si une tâche porte une cause racine ou une erreur héritée selon la classification demandée.
Public Function CoreDiagnostics_TaskHasClassification( _
    ByVal coreDiagnostics As Object, _
    ByVal taskId As String, _
    ByVal classification As String) As Boolean

    Dim records As Collection
    Dim record As Variant

    Set records = CoreDiagnostics_ForTask(coreDiagnostics, taskId)
    If records Is Nothing Then Exit Function
    For Each record In records
        If IsObject(record) Then
            If StrComp(CStr(record("Classification")), classification, vbTextCompare) = 0 Then
                CoreDiagnostics_TaskHasClassification = True
                Exit Function
            End If
        End If
    Next record

End Function


' Retourne l'objet lié au premier diagnostic correspondant au code recherché, notamment la tâche source d'une propagation.
Public Function CoreDiagnostics_TaskRelatedObjectForCode( _
    ByVal coreDiagnostics As Object, _
    ByVal taskId As String, _
    ByVal diagnosticCode As String) As String

    Dim records As Collection
    Dim record As Variant

    Set records = CoreDiagnostics_ForTask(coreDiagnostics, taskId)
    If records Is Nothing Then Exit Function
    For Each record In records
        If IsObject(record) Then
            If StrComp(CStr(record("Code")), diagnosticCode, vbTextCompare) = 0 Then
                CoreDiagnostics_TaskRelatedObjectForCode = CStr(record("RelatedObjectID"))
                Exit Function
            End If
        End If
    Next record

End Function


' Construit l'identité de dédoublonnage à partir du code, de la classification, de l'objet lié, de la famille et des arguments triés ; n'y inclut pas le détail spécialisé.
Private Function CoreDiagnostics_RecordSignature( _
    ByVal diagnosticCode As String, _
    ByVal diagnosticArguments As Object, _
    ByVal classification As String, _
    ByVal relatedObjectId As String, _
    ByVal family As String) As String

    Dim keys As Variant
    Dim i As Long
    Dim key As String

    CoreDiagnostics_RecordSignature = UCase$(Trim$(diagnosticCode)) & "|" & _
        UCase$(Trim$(classification)) & "|" & Trim$(relatedObjectId) & "|" & _
        UCase$(Trim$(family))
    If diagnosticArguments Is Nothing Then Exit Function
    If diagnosticArguments.Count = 0 Then Exit Function

    keys = diagnosticArguments.Keys
    CoreDiagnostics_SortStrings keys
    For i = LBound(keys) To UBound(keys)
        key = CStr(keys(i))
        CoreDiagnostics_RecordSignature = CoreDiagnostics_RecordSignature & "|" & _
            UCase$(Trim$(key)) & "=" & CStr(diagnosticArguments(key))
    Next i

End Function


' Ordonne les clés d'arguments sans tenir compte de la casse pour rendre la signature indépendante de leur ordre d'insertion.
Private Sub CoreDiagnostics_SortStrings(ByRef values As Variant)

    Dim i As Long
    Dim j As Long
    Dim tmp As Variant

    For i = LBound(values) To UBound(values) - 1
        For j = i + 1 To UBound(values)
            If StrComp(CStr(values(i)), CStr(values(j)), vbTextCompare) > 0 Then
                tmp = values(i)
                values(i) = values(j)
                values(j) = tmp
            End If
        Next j
    Next i

End Sub
