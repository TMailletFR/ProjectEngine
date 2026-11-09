Attribute VB_Name = "mod_GanttSimulationMessages"
Option Explicit

' Nom et mission : mod_GanttSimulationMessages prépare les diagnostics présentés pendant les tests, scénarios et verrouillages Gantt.
' Responsabilité : formater et regrouper les messages, distinguer les erreurs racines des erreurs dérivées et consulter les indicateurs d'erreur des résultats de test.
' Entrées : ensembles d'ID, correspondances WBS, diagnostics Core, clés de traduction et descriptions d'erreur.
' Sorties : messages bilingues ajoutés à une collection ou présentés par la console, listes abrégées et ensemble d'erreurs racines filtré.
' Interactions : le catalogue fournit les textes ; les diagnostics Core donnent les classifications ; le pont de calcul porte la collection et l'affichage de console.
' Limites : ne recalcule ni simulation ni planning, ne dessine pas le Gantt et ne doit pas transformer une erreur héritée en cause racine.


' Prépare un diagnostic regroupé des ID et WBS concernés, puis l'ajoute à la collection reçue ou ouvre sa présentation par la console commune.
Public Sub ShowGanttLiveGroupedMessage( _
    ByVal idsDict As Object, _
    ByVal idToWbs As Object, _
    ByVal messageKey As String, _
    ByVal boxStyle As VbMsgBoxStyle, _
    Optional ByVal consoleMessages As Variant)

    Dim msgType As String
    Dim localMessages As Collection

    If idsDict Is Nothing Then Exit Sub
    If idsDict.Count = 0 Then Exit Sub

    msgType = GanttLive_MessageTypeFromMsgBoxStyle(boxStyle)

    If GanttLive_HasConsoleCollection(consoleMessages) Then
        CalcBridge_AddConsoleMessage consoleMessages, msgType, _
            CalcBridge_BuildGroupedMessage(idsDict, idToWbs, messageKey)
    Else
        Set localMessages = New Collection
        CalcBridge_AddConsoleMessage localMessages, msgType, _
            CalcBridge_BuildGroupedMessage(idsDict, idToWbs, messageKey)
        CalcBridge_ShowPlanningConsole localMessages
    End If

End Sub

' Abrège les identifiants à afficher dans un diagnostic de simulation et indique le nombre d'éléments restants.
Private Function BuildInlineList_GanttLive(ByVal idsDict As Object, ByVal maxItems As Long) As String

    Dim result As String
    Dim key As Variant
    Dim countShown As Long
    Dim totalCount As Long

    result = ""
    countShown = 0
    totalCount = idsDict.Count

    For Each key In idsDict.Keys
        countShown = countShown + 1
        If countShown <= maxItems Then
            If result <> "" Then result = result & " / "
            result = result & CStr(key)
        Else
            Exit For
        End If
    Next key

    If totalCount > maxItems Then
        result = result & " / +" & CStr(totalCount - maxItems)
    End If

    BuildInlineList_GanttLive = result

End Function

' Construit la liste bornée des WBS normalisées correspondant aux ID du diagnostic, avec un tiret pour une correspondance absente.
Private Function BuildInlineWBSList_GanttLive(ByVal idsDict As Object, ByVal idToWbs As Object, ByVal maxItems As Long) As String

    Dim result As String
    Dim key As Variant
    Dim countShown As Long
    Dim totalCount As Long
    Dim itemText As String

    result = ""
    countShown = 0
    totalCount = idsDict.Count

    For Each key In idsDict.Keys
        countShown = countShown + 1
        If countShown <= maxItems Then
            If idToWbs.Exists(CStr(key)) Then
                itemText = NormalizeWBS(CStr(idToWbs(CStr(key))))
            Else
                itemText = "-"
            End If

            If result <> "" Then result = result & " / "
            result = result & itemText
        Else
            Exit For
        End If
    Next key

    If totalCount > maxItems Then
        result = result & " / +" & CStr(totalCount - maxItems)
    End If

    BuildInlineWBSList_GanttLive = result

End Function

' Retire de l'ensemble des causes racines les tâches que les diagnostics Core ne classent pas ROOT, sans effacer l'ensemble général des erreurs.
Public Sub GanttLive_RemoveDerivedLOERootErrors( _
    ByVal coreDiagnostics As Object, _
    ByVal errorIds As Object, _
    ByVal rootErrorIds As Object)

    Dim removeIds As Object
    Dim oneId As Variant

    If errorIds Is Nothing Then Exit Sub
    If rootErrorIds Is Nothing Then Exit Sub
    If rootErrorIds.Count = 0 Then Exit Sub

    Set removeIds = CreateObject("Scripting.Dictionary")

    For Each oneId In rootErrorIds.Keys
        If Not CoreDiagnostics_TaskHasClassification(coreDiagnostics, CStr(oneId), "ROOT") Then
            removeIds(CStr(oneId)) = True
        End If
    Next oneId

    For Each oneId In removeIds.Keys
        If rootErrorIds.Exists(CStr(oneId)) Then rootErrorIds.Remove CStr(oneId)
    Next oneId

End Sub

' Recherche un marqueur ERROR dans les résultats de test et considère une erreur de lecture comme bloquante ; une table vide, absente ou sans colonne de drapeau renvoie ici faux.
Public Function GanttLive_CalcGanttTestHasErrors(ByVal tblTest As ListObject) As Boolean

    Dim mapTest As Object
    Dim arr As Variant
    Dim r As Long

    On Error GoTo SafeExit

    GanttLive_CalcGanttTestHasErrors = False

    If tblTest Is Nothing Then Exit Function
    If tblTest.DataBodyRange Is Nothing Then Exit Function

    Set mapTest = CanonicalIdentity_BuildColumnMap(tblTest)

    If Not mapTest.Exists("Error Flag") Then Exit Function

    arr = tblTest.DataBodyRange.value

    For r = 1 To UBound(arr, 1)
        If UCase$(Trim$(CStr(arr(r, mapTest("Error Flag"))))) = "ERROR" Then
            GanttLive_CalcGanttTestHasErrors = True
            Exit Function
        End If
    Next r

    Exit Function

SafeExit:
    GanttLive_CalcGanttTestHasErrors = True

End Function

' Vérifie que l'argument facultatif est un objet présent avant d'y accumuler les messages ; ne contrôle pas son type précis.
Public Function GanttLive_HasConsoleCollection(Optional ByVal consoleMessages As Variant) As Boolean

    On Error GoTo SafeExit

    If IsMissing(consoleMessages) Then Exit Function
    If IsObject(consoleMessages) Then
        If Not consoleMessages Is Nothing Then
            GanttLive_HasConsoleCollection = True
        End If
    End If

SafeExit:
End Function

' Convertit les indicateurs d'icône de message en gravité STOP, WARNING ou INFO pour conserver le circuit commun de console.
Private Function GanttLive_MessageTypeFromMsgBoxStyle(ByVal boxStyle As VbMsgBoxStyle) As String

    If (boxStyle And vbCritical) = vbCritical Then
        GanttLive_MessageTypeFromMsgBoxStyle = "STOP"
    ElseIf (boxStyle And vbExclamation) = vbExclamation Then
        GanttLive_MessageTypeFromMsgBoxStyle = "WARNING"
    Else
        GanttLive_MessageTypeFromMsgBoxStyle = "INFO"
    End If

End Function

' Reconnaît un texte commençant par FR: et contenant EN: pour éviter de l'envelopper une seconde fois dans un diagnostic bilingue.
Private Function GanttLive_IsStructuredBiMessage(ByVal msgText As String) As Boolean

    Dim txt As String

    txt = LTrim$(CStr(msgText))

    GanttLive_IsStructuredBiMessage = _
        (Left$(txt, 3) = "FR:" And InStr(1, txt, "EN:", vbTextCompare) > 0)

End Function

' Conserve directement une erreur déjà structurée FR/EN ; sinon l'insère dans le message de catalogue qui précise la fonction et les détails de l'erreur VBA.
Public Sub GanttLive_AddVbaOrStructuredError( _
    ByVal consoleMessages As Collection, _
    ByVal functionName As String, _
    ByVal errDescription As String)

    If consoleMessages Is Nothing Then Exit Sub

    If GanttLive_IsStructuredBiMessage(errDescription) Then
        CalcBridge_AddConsoleMessage consoleMessages, "STOP", Trim$(CStr(errDescription))
    Else
        GanttLive_AddBiConsoleMessage consoleMessages, "STOP", _
            "GANTT.SIMULATION.VBA_ERROR", _
            TextCatalog_Arguments("Function", functionName, "Details", errDescription)
    End If

End Sub

' Formate la clé demandée dans les deux langues avec les mêmes arguments puis ajoute le message à la collection du workflow.
Public Sub GanttLive_AddBiConsoleMessage( _
    ByVal consoleMessages As Collection, _
    ByVal msgType As String, _
    ByVal messageKey As String, _
    Optional ByVal namedArguments As Object = Nothing)

    Dim msg As String

    If consoleMessages Is Nothing Then Exit Sub

    msg = PlanningMessageText_Format(messageKey, namedArguments, namedArguments)

    CalcBridge_AddConsoleMessage consoleMessages, msgType, msg

End Sub
