Attribute VB_Name = "mod_RuntimeWorkflow"
Option Explicit

' Nom et mission : mod_RuntimeWorkflow suit l'emboîtement des opérations de planning et leurs résultats de commande.
' Responsabilité : possède la pile des contextes, les messages d'affichage différé, les modes d'affichage et les bilans successifs des commandes exécutées.
' Entrées : débuts et fins d'opérations, gravités observées, changements de saisie et collections de messages à différer.
' Sorties : identifiants de contexte, dernier résultat de commande, indications d'affichage et messages différés remis à l'appelant.
' Interactions : vérifie l'autorisation de schéma, informe le suivi du déplacement Gantt en fin d'opération et déclenche la projection d'historique en attente.
' Limites : ne calcule ni dates ni diagnostics ; l'autorisation générale d'affichage reste permissive et le report vers l'opération racine concerne des commandes précises.


'===============================================================================
' DOMAINE / DOMAIN : Runtime Workflow
'
' FR
' Possede la pile des workflows, le report d'affichage et le contexte d'execution planning.
' Ne calcule pas et ne produit pas les messages metier.
'
' EN
' Owns workflow nesting, deferred display and planning execution context.
' Does not calculate or produce business messages.
'
' CONTRATS / CONTRACTS : BeginPlanningWorkflow, EndPlanningWorkflow, BeginPlanningWorkflowStopOnlyDisplay, EndPlanningWorkflowStopOnlyDisplay, IsPlanningWorkflowStopOnlyDisplay, BeginPlanningWorkflowFinalDisplay, EndPlanningWorkflowFinalDisplay, IsPlanningWorkflowFinalDisplay
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


Private gPlanningWorkflowStack As Collection
Private gPlanningWorkflowSequence As Long
Private gPlanningWorkflowDisplayOwnerId As String
Private gPlanningWorkflowDeferredDisplayMessages As Collection
Private gPlanningWorkflowStopOnlyDisplayDepth As Long
Private gPlanningWorkflowFinalDisplayDepth As Long
Private mCommandRuns As Collection
Private mCommandResults As Object
Private mCommandSequence As Long

' Terminal receipts belong to the execution owner, not to tutorial pagination.

' Empile un bilan de commande en cours avec un identifiant séquentiel, sans avertissement et avec des entrées déclarées courantes.
Public Function WorkflowCommand_Begin(ByVal command As String) As Long
    Dim receipt As Object
    If mCommandRuns Is Nothing Then Set mCommandRuns = New Collection
    If mCommandResults Is Nothing Then Set mCommandResults = CreateObject("Scripting.Dictionary")
    mCommandSequence = mCommandSequence + 1
    Set receipt = CreateObject("Scripting.Dictionary")
    receipt("RunId") = mCommandSequence
    receipt("Command") = command
    receipt("Status") = "RUNNING"
    receipt("Warning") = False
    receipt("InputsCurrent") = True
    mCommandRuns.Add receipt
    WorkflowCommand_Begin = mCommandSequence
End Function


' Marque les derniers résultats enregistrés comme antérieurs à une modification des entrées.
Public Sub WorkflowCommand_InputsChanged()
    Dim key As Variant
    If mCommandResults Is Nothing Then Exit Sub
    For Each key In mCommandResults.Keys
        mCommandResults(key)("InputsCurrent") = False
    Next key
End Sub


' Reporte un arrêt ou un avertissement sur toutes les commandes actuellement imbriquées pour que le parent ne perde pas ce résultat.
Public Sub WorkflowCommand_Observe(ByVal severity As String)
    Dim receipt As Object
    If mCommandRuns Is Nothing Then Exit Sub
    For Each receipt In mCommandRuns
        Select Case UCase$(Trim$(severity))
            Case "STOP": receipt("Status") = "STOP"
            Case "WARNING", "WARN": receipt("Warning") = True
        End Select
    Next receipt
End Sub


' Fait observer aux commandes en cours la gravité de chaque message de la collection fournie.
Public Sub WorkflowCommand_ObserveMessages(ByVal messages As Collection)
    Dim item As Variant
    If messages Is Nothing Then Exit Sub
    If mCommandRuns Is Nothing Then Exit Sub
    If mCommandRuns.Count = 0 Then Exit Sub
    For Each item In messages
        WorkflowCommand_Observe CStr(item("Type"))
    Next item
End Sub


' Clôt le bilan appartenant au sommet de pile, détermine son résultat et le mémorise par commande. Propage un échec ou un avertissement aux commandes parentes.
Public Sub WorkflowCommand_End(ByVal runId As Long, ByVal completed As Boolean, _
                               Optional ByVal failure As String = "")
    Dim receipt As Object, parent As Object
    If mCommandRuns Is Nothing Then Exit Sub
    If mCommandRuns.Count = 0 Then Exit Sub
    Set receipt = mCommandRuns(mCommandRuns.Count)
    If CLng(receipt("RunId")) <> runId Then Err.Raise 5, "WorkflowCommand_End", "Command receipt ownership mismatch"
    If Len(failure) > 0 Then
        receipt("Status") = failure
    ElseIf receipt("Status") <> "STOP" And receipt("Status") <> "CANCELLED" Then
        If Not completed Then
            receipt("Status") = "REJECTED"
        ElseIf CBool(receipt("Warning")) Then
            receipt("Status") = "WARNING_NONBLOCKING"
        Else
            receipt("Status") = "SUCCESS"
        End If
    End If
    mCommandRuns.Remove mCommandRuns.Count
    Set mCommandResults(CStr(receipt("Command"))) = receipt
    ' A nested command failure cannot disappear when its parent finishes.
    For Each parent In mCommandRuns
        If receipt("Status") = "WARNING_NONBLOCKING" Then parent("Warning") = True
        If receipt("Status") <> "SUCCESS" And receipt("Status") <> "WARNING_NONBLOCKING" Then parent("Status") = "STOP"
    Next parent
End Sub


' Retourne le dernier bilan d'une commande, ou le plus récent parmi elle et une commande équivalente, avec son statut et la validité des entrées.
Public Function WorkflowCommand_LastResult(ByVal command As String, Optional ByVal equivalentCommand As String = "") As Variant
    Dim receipt As Object, equivalentReceipt As Object
    WorkflowCommand_LastResult = Array(0&, command, "NONE", False)
    If mCommandResults Is Nothing Then Exit Function
    If mCommandResults.Exists(command) Then Set receipt = mCommandResults(command)
    If Len(equivalentCommand) > 0 Then
        If mCommandResults.Exists(equivalentCommand) Then
            Set equivalentReceipt = mCommandResults(equivalentCommand)
            If receipt Is Nothing Then
                Set receipt = equivalentReceipt
                command = equivalentCommand
            ElseIf CLng(equivalentReceipt("RunId")) > CLng(receipt("RunId")) Then
                Set receipt = equivalentReceipt
                command = equivalentCommand
            End If
        End If
    End If
    If receipt Is Nothing Then Exit Function
    WorkflowCommand_LastResult = Array(CLng(receipt("RunId")), command, CStr(receipt("Status")), CBool(receipt("InputsCurrent")))
End Function

' Crée et empile un contexte relié à son parent et à sa racine ; la première opération devient responsable de l'affichage racine.
Public Function BeginPlanningWorkflow(Optional ByVal sourceProcedure As String = "") As String

    Dim ctx As Object
    Dim parentCtx As Object
    Dim parentId As String
    Dim rootId As String
    Dim depth As Long

    EnsurePlanningWorkflowStack
    If Not ValidatePlanningWorkflowStack() Then
        ResetPlanningWorkflowContextSafe "BeginPlanningWorkflow.InvalidStack"
    End If

    If gPlanningWorkflowStack.Count > 0 Then
        Set parentCtx = gPlanningWorkflowStack(gPlanningWorkflowStack.Count)
        parentId = CStr(parentCtx("WorkflowId"))
        rootId = CStr(parentCtx("RootWorkflowId"))
        depth = CLng(parentCtx("WorkflowDepth")) + 1
    Else
        parentId = vbNullString
        depth = 1
    End If

    gPlanningWorkflowSequence = gPlanningWorkflowSequence + 1
    Set ctx = CreateObject("Scripting.Dictionary")
    ctx("WorkflowId") = BuildPlanningWorkflowId(sourceProcedure)
    ctx("ParentWorkflowId") = parentId
    If rootId = "" Then
        ctx("RootWorkflowId") = CStr(ctx("WorkflowId"))
    Else
        ctx("RootWorkflowId") = rootId
    End If
    ctx("WorkflowDepth") = depth
    ctx("SourceProcedure") = Trim$(sourceProcedure)
    ctx("StartedAt") = Now

    If Not ValidatePlanningWorkflowContext(ctx, depth, parentId, CStr(ctx("RootWorkflowId"))) Then
        ResetPlanningWorkflowContextSafe "BeginPlanningWorkflow.InvalidNewContext"
        Exit Function
    End If

    gPlanningWorkflowStack.Add ctx
    If depth = 1 Then
        gPlanningWorkflowDisplayOwnerId = CStr(ctx("WorkflowId"))
    End If
    BeginPlanningWorkflow = CStr(ctx("WorkflowId"))

End Function

' Dépile l'opération courante ; à la sortie de la racine, réconcilie la surveillance Gantt et projette l'historique en attente.
Public Sub EndPlanningWorkflow()

    EnsurePlanningWorkflowStack
    If gPlanningWorkflowStack.Count = 0 Then
        TracePlanningWorkflow "EndPlanningWorkflow ignored: stack is already empty."
        Exit Sub
    End If

    gPlanningWorkflowStack.Remove gPlanningWorkflowStack.Count
    If gPlanningWorkflowStack.Count = 0 Then
        gPlanningWorkflowDisplayOwnerId = vbNullString
        On Error Resume Next
        GanttDrag_ReconcileWatchState
        On Error GoTo 0
        EventHistory_FlushPendingProjection
    End If
    If Not ValidatePlanningWorkflowStack() Then
        ResetPlanningWorkflowContextSafe "EndPlanningWorkflow.InvalidStackAfterPop"
    End If

End Sub

' Vide la pile, les messages différés et les niveaux de modes d'affichage sans réinitialiser les bilans de commandes.
Private Sub ClearPlanningWorkflowContext()

    Set gPlanningWorkflowStack = New Collection
    gPlanningWorkflowDisplayOwnerId = vbNullString
    Set gPlanningWorkflowDeferredDisplayMessages = New Collection
    gPlanningWorkflowStopOnlyDisplayDepth = 0
    gPlanningWorkflowFinalDisplayDepth = 0

End Sub

' Entre dans un niveau où la console doit limiter l'affichage aux messages bloquants.
Public Sub BeginPlanningWorkflowStopOnlyDisplay()

    gPlanningWorkflowStopOnlyDisplayDepth = gPlanningWorkflowStopOnlyDisplayDepth + 1

End Sub

' Quitte un niveau d'affichage limité aux arrêts sans laisser son compteur devenir négatif.
Public Sub EndPlanningWorkflowStopOnlyDisplay()

    If gPlanningWorkflowStopOnlyDisplayDepth > 0 Then
        gPlanningWorkflowStopOnlyDisplayDepth = gPlanningWorkflowStopOnlyDisplayDepth - 1
    End If

End Sub

' Indique si au moins une demande imbriquée limite encore l'affichage aux arrêts.
Public Function IsPlanningWorkflowStopOnlyDisplay() As Boolean

    IsPlanningWorkflowStopOnlyDisplay = (gPlanningWorkflowStopOnlyDisplayDepth > 0)

End Function

' Ouvre une phase d'affichage final qui dispense du report habituel vers la racine.
Public Sub BeginPlanningWorkflowFinalDisplay()

    gPlanningWorkflowFinalDisplayDepth = gPlanningWorkflowFinalDisplayDepth + 1

End Sub

' Ferme un niveau de phase d'affichage final en protégeant le compteur contre les sorties surnuméraires.
Public Sub EndPlanningWorkflowFinalDisplay()

    If gPlanningWorkflowFinalDisplayDepth > 0 Then
        gPlanningWorkflowFinalDisplayDepth = gPlanningWorkflowFinalDisplayDepth - 1
    End If

End Sub

' Indique si une phase d'affichage final est encore active.
Public Function IsPlanningWorkflowFinalDisplay() As Boolean

    IsPlanningWorkflowFinalDisplay = (gPlanningWorkflowFinalDisplayDepth > 0)

End Function

' Trace la raison d'une remise à zéro puis abandonne les contextes et messages différés devenus incohérents.
Public Sub ResetPlanningWorkflowContextSafe(Optional ByVal reason As String = "")

    TracePlanningWorkflow "Reset workflow context. Reason: " & Trim$(reason)
    ClearPlanningWorkflowContext

End Sub

' Exige un classeur autorisé à l'écriture et ouvre un contexte seulement s'il n'en existe pas ; le résultat indique à l'appelant s'il doit en assurer la fermeture.
Public Function EnsurePlanningWorkflowStarted(Optional ByVal sourceProcedure As String = "") As Boolean

    WorkbookSchema_RequireWritable
    EnsurePlanningWorkflowStack
    If Not ValidatePlanningWorkflowStack() Then
        ResetPlanningWorkflowContextSafe "EnsurePlanningWorkflowStarted.InvalidStack"
    End If

    If gPlanningWorkflowStack.Count = 0 Then
        BeginPlanningWorkflow sourceProcedure
        EnsurePlanningWorkflowStarted = True
    Else
        EnsurePlanningWorkflowStarted = False
    End If

End Function

' Vérifie et répare au besoin la pile avant d'indiquer si une opération de planning est active.
Public Function IsPlanningWorkflowActive() As Boolean

    EnsurePlanningWorkflowStack
    If Not ValidatePlanningWorkflowStack() Then
        ResetPlanningWorkflowContextSafe "IsPlanningWorkflowActive.InvalidStack"
    End If
    IsPlanningWorkflowActive = (gPlanningWorkflowStack.Count > 0)

End Function

' Récupère le contexte au sommet d'une pile contrôlée, ou Nothing lorsqu'aucune opération n'est active.
Private Function GetCurrentPlanningWorkflow() As Object

    EnsurePlanningWorkflowStack
    If Not ValidatePlanningWorkflowStack() Then
        ResetPlanningWorkflowContextSafe "GetCurrentPlanningWorkflow.InvalidStack"
    End If

    If gPlanningWorkflowStack.Count = 0 Then
        Set GetCurrentPlanningWorkflow = Nothing
    Else
        Set GetCurrentPlanningWorkflow = gPlanningWorkflowStack(gPlanningWorkflowStack.Count)
    End If

End Function

' Contrôle la continuité des profondeurs, des parents et de la racine pour tous les contextes empilés.
Private Function ValidatePlanningWorkflowStack() As Boolean

    Dim i As Long
    Dim ctx As Object
    Dim previousCtx As Object
    Dim rootId As String
    Dim expectedParentId As String

    EnsurePlanningWorkflowStack
    ValidatePlanningWorkflowStack = True

    For i = 1 To gPlanningWorkflowStack.Count
        If Not IsObject(gPlanningWorkflowStack(i)) Then
            TracePlanningWorkflow "Invalid workflow stack: item is not an object at depth " & CStr(i)
            ValidatePlanningWorkflowStack = False
            Exit Function
        End If

        Set ctx = gPlanningWorkflowStack(i)
        If i = 1 Then
            expectedParentId = vbNullString
            If WorkflowContextHasKey(ctx, "WorkflowId") Then rootId = CStr(ctx("WorkflowId"))
        Else
            Set previousCtx = gPlanningWorkflowStack(i - 1)
            expectedParentId = CStr(previousCtx("WorkflowId"))
        End If

        If Not WorkflowContextHasKey(ctx, "RootWorkflowId") Then
            ValidatePlanningWorkflowStack = False
            Exit Function
        End If

        If rootId = "" Then rootId = CStr(ctx("RootWorkflowId"))

        If Not ValidatePlanningWorkflowContext(ctx, i, expectedParentId, rootId) Then
            ValidatePlanningWorkflowStack = False
            Exit Function
        End If
    Next i

End Function

' Indique si l'opération courante est racine ; l'absence de contexte est également considérée comme un appel racine.
Public Function IsRootPlanningWorkflow() As Boolean

    Dim ctx As Object

    Set ctx = GetCurrentPlanningWorkflow()
    If ctx Is Nothing Then
        IsRootPlanningWorkflow = True
    Else
        IsRootPlanningWorkflow = (CLng(ctx("WorkflowDepth")) <= 1)
    End If

End Function

' Expose l'identifiant mémorisé comme responsable de l'affichage de l'opération racine.
Private Function GetPlanningWorkflowDisplayOwnerId() As String

    GetPlanningWorkflowDisplayOwnerId = gPlanningWorkflowDisplayOwnerId

End Function

' Autorise toujours l'affichage à ce stade et trace les demandes sans contexte ou venant d'un enfant ; n'impose pas une exclusivité de la racine.
Public Function CanCurrentWorkflowDisplay(Optional ByVal sourceProcedure As String = "") As Boolean

    Dim ctx As Object

    Set ctx = GetCurrentPlanningWorkflow()

    'Soft transition: child displays are still allowed for compatibility.
    'The trace makes future root-only ownership observable before enforcement.
    CanCurrentWorkflowDisplay = True

    If ctx Is Nothing Then
        TracePlanningWorkflow "Display requested without active workflow. Source=" & Trim$(sourceProcedure)
    ElseIf Not IsRootPlanningWorkflow() Then
        TracePlanningWorkflow "Child workflow display allowed in soft mode. Source=" & _
            Trim$(sourceProcedure) & " WorkflowId=" & CStr(ctx("WorkflowId")) & _
            " RootWorkflowId=" & CStr(ctx("RootWorkflowId"))
    ElseIf Trim$(gPlanningWorkflowDisplayOwnerId) <> "" _
        And CStr(ctx("WorkflowId")) <> gPlanningWorkflowDisplayOwnerId Then
        TracePlanningWorkflow "Display requested by non-owner root in soft mode. Source=" & _
            Trim$(sourceProcedure) & " WorkflowId=" & CStr(ctx("WorkflowId")) & _
            " DisplayOwner=" & gPlanningWorkflowDisplayOwnerId
    End If

End Function

' Reporte l'affichage pour Run_Full_Update ou les enfants de Run_Gantt_Lock_Changes, sauf pendant la phase d'affichage final.
Public Function ShouldDeferCurrentWorkflowDisplayToRoot(Optional ByVal sourceProcedure As String = "") As Boolean

    Dim ctx As Object
    Dim rootCtx As Object
    Dim rootSource As String

    Set ctx = GetCurrentPlanningWorkflow()
    If ctx Is Nothing Then Exit Function

    Set rootCtx = GetRootPlanningWorkflow()
    If rootCtx Is Nothing Then Exit Function
    If IsPlanningWorkflowFinalDisplay() Then Exit Function

    rootSource = UCase$(Trim$(CStr(rootCtx("SourceProcedure"))))
    If rootSource = "RUN_FULL_UPDATE" Then
        ShouldDeferCurrentWorkflowDisplayToRoot = True
    Else
        ShouldDeferCurrentWorkflowDisplayToRoot = (Not IsRootPlanningWorkflow() And rootSource = "RUN_GANTT_LOCK_CHANGES")
    End If

    If ShouldDeferCurrentWorkflowDisplayToRoot Then
        TracePlanningWorkflow "Workflow display deferred to root. Source=" & _
            Trim$(sourceProcedure) & " WorkflowId=" & CStr(ctx("WorkflowId")) & _
            " RootWorkflowId=" & CStr(ctx("RootWorkflowId"))
    End If

End Function

' Ajoute les messages fournis à la file d'affichage différé sans les copier ni les journaliser.
Public Sub DeferPlanningWorkflowDisplayMessages(ByVal messages As Collection)

    Dim item As Variant

    If messages Is Nothing Then Exit Sub
    If messages.Count = 0 Then Exit Sub

    EnsurePlanningWorkflowDeferredMessages

    For Each item In messages
        gPlanningWorkflowDeferredDisplayMessages.Add item
    Next item

End Sub

' Transfère les messages différés à la collection de l'appelant puis vide la file d'attente.
Public Sub DrainPlanningWorkflowDeferredDisplayMessages(ByVal targetMessages As Collection)

    Dim item As Variant

    If targetMessages Is Nothing Then Exit Sub

    EnsurePlanningWorkflowDeferredMessages
    If gPlanningWorkflowDeferredDisplayMessages.Count = 0 Then Exit Sub

    For Each item In gPlanningWorkflowDeferredDisplayMessages
        targetMessages.Add item
    Next item

    Set gPlanningWorkflowDeferredDisplayMessages = New Collection

End Sub

' Fournit l'identifiant de l'opération courante ou un texte vide hors opération.
Public Function GetCurrentPlanningWorkflowId() As String

    Dim ctx As Object

    Set ctx = GetCurrentPlanningWorkflow()
    If ctx Is Nothing Then
        GetCurrentPlanningWorkflowId = vbNullString
    Else
        GetCurrentPlanningWorkflowId = CStr(ctx("WorkflowId"))
    End If

End Function

' Fournit l'identifiant racine partagé par les opérations imbriquées pour relier leurs traces.
Public Function GetCurrentPlanningRootWorkflowId() As String

    Dim ctx As Object

    Set ctx = GetCurrentPlanningWorkflow()
    If ctx Is Nothing Then
        GetCurrentPlanningRootWorkflowId = vbNullString
    Else
        GetCurrentPlanningRootWorkflowId = CStr(ctx("RootWorkflowId"))
    End If

End Function

' Donne le niveau d'imbrication courant, avec zéro lorsqu'aucune opération n'est active.
Public Function GetCurrentPlanningWorkflowDepth() As Long

    Dim ctx As Object

    Set ctx = GetCurrentPlanningWorkflow()
    If ctx Is Nothing Then
        GetCurrentPlanningWorkflowDepth = 0
    Else
        GetCurrentPlanningWorkflowDepth = CLng(ctx("WorkflowDepth"))
    End If

End Function

' Récupère le premier contexte de la pile, qui représente l'opération englobante.
Private Function GetRootPlanningWorkflow() As Object

    EnsurePlanningWorkflowStack
    If gPlanningWorkflowStack.Count = 0 Then
        Set GetRootPlanningWorkflow = Nothing
    Else
        Set GetRootPlanningWorkflow = gPlanningWorkflowStack(1)
    End If

End Function

' Crée la collection de contextes lors de sa première utilisation sans ouvrir d'opération.
Private Sub EnsurePlanningWorkflowStack()

    If gPlanningWorkflowStack Is Nothing Then
        Set gPlanningWorkflowStack = New Collection
    End If

End Sub

' Prépare la collection d'attente avant tout ajout ou transfert de messages différés.
Private Sub EnsurePlanningWorkflowDeferredMessages()

    If gPlanningWorkflowDeferredDisplayMessages Is Nothing Then
        Set gPlanningWorkflowDeferredDisplayMessages = New Collection
    End If

End Sub

' Vérifie les champs obligatoires d'un contexte et leur accord avec la profondeur, le parent et la racine attendus.
Private Function ValidatePlanningWorkflowContext( _
    ByVal ctx As Object, _
    ByVal expectedDepth As Long, _
    ByVal expectedParentId As String, _
    ByVal expectedRootId As String) As Boolean

    ValidatePlanningWorkflowContext = False

    If ctx Is Nothing Then
        TracePlanningWorkflow "Invalid workflow context: context is Nothing."
        Exit Function
    End If

    If Not WorkflowContextHasKey(ctx, "WorkflowId") Then Exit Function
    If Not WorkflowContextHasKey(ctx, "ParentWorkflowId") Then Exit Function
    If Not WorkflowContextHasKey(ctx, "RootWorkflowId") Then Exit Function
    If Not WorkflowContextHasKey(ctx, "WorkflowDepth") Then Exit Function
    If Not WorkflowContextHasKey(ctx, "SourceProcedure") Then Exit Function
    If Not WorkflowContextHasKey(ctx, "StartedAt") Then Exit Function

    If Trim$(CStr(ctx("WorkflowId"))) = "" Then
        TracePlanningWorkflow "Invalid workflow context: empty WorkflowId."
        Exit Function
    End If

    If CLng(ctx("WorkflowDepth")) <> expectedDepth Or CLng(ctx("WorkflowDepth")) < 1 Then
        TracePlanningWorkflow "Invalid workflow context depth. Actual=" & _
            CStr(ctx("WorkflowDepth")) & " Expected=" & CStr(expectedDepth)
        Exit Function
    End If

    If CStr(ctx("ParentWorkflowId")) <> expectedParentId Then
        TracePlanningWorkflow "Invalid workflow parent. Actual=" & _
            CStr(ctx("ParentWorkflowId")) & " Expected=" & expectedParentId
        Exit Function
    End If

    If CStr(ctx("RootWorkflowId")) <> expectedRootId Or Trim$(CStr(ctx("RootWorkflowId"))) = "" Then
        TracePlanningWorkflow "Invalid workflow root. Actual=" & _
            CStr(ctx("RootWorkflowId")) & " Expected=" & expectedRootId
        Exit Function
    End If

    ValidatePlanningWorkflowContext = True

End Function

' Contrôle l'accès à un champ du contexte et trace son absence ou son impossibilité de lecture.
Private Function WorkflowContextHasKey(ByVal ctx As Object, ByVal keyName As String) As Boolean

    On Error GoTo MissingKey
    WorkflowContextHasKey = ctx.Exists(keyName)
    If Not WorkflowContextHasKey Then
        TracePlanningWorkflow "Invalid workflow context: missing key " & keyName
    End If
    Exit Function

MissingKey:
    WorkflowContextHasKey = False
    TracePlanningWorkflow "Invalid workflow context: cannot read key " & keyName

End Function

' Écrit une trace de diagnostic dans la fenêtre d'exécution VBA, sans message utilisateur ni stockage dans l'historique.
Private Sub TracePlanningWorkflow(ByVal messageText As String)

    Debug.Print "PlanningWorkflow: " & messageText

End Sub

' Compose un identifiant d'opération à partir de l'heure, de la séquence de session et du nom de la procédure appelante.
Private Function BuildPlanningWorkflowId(ByVal sourceProcedure As String) As String

    Dim cleanSource As String

    cleanSource = Trim$(sourceProcedure)
    If cleanSource = "" Then cleanSource = "Workflow"

    BuildPlanningWorkflowId = _
        Format$(Now, "yyyymmdd-hhnnss") & "-" & _
        Format$(gPlanningWorkflowSequence, "0000") & "-" & _
        CleanPlanningWorkflowIdPart(cleanSource)

End Function

' Remplace les caractères non alphanumériques du nom source par des soulignements pour l'intégrer à l'identifiant de contexte.
Private Function CleanPlanningWorkflowIdPart(ByVal value As String) As String

    Dim i As Long
    Dim ch As String
    Dim result As String

    For i = 1 To Len(value)
        ch = Mid$(value, i, 1)
        If ch Like "[A-Za-z0-9_]" Then
            result = result & ch
        Else
            result = result & "_"
        End If
    Next i

    CleanPlanningWorkflowIdPart = result

End Function




