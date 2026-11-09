Attribute VB_Name = "mod_GanttTestAnalyticsSnapshot"
Option Explicit

' Nom et mission : mod_GanttTestAnalyticsSnapshot conserve la projection Test qui réunit résultats temporels et analytics par tâche.
' Responsabilité : construit et remplace le dictionnaire de session utilisé pour présenter un état Test cohérent.
' Entrées : résultats de simulation et marges et indicateurs analytiques indexés par le même identifiant de tâche.
' Sorties : projection combinée, accès aux marges et chemins et indicateur de présence du dictionnaire.
' Interactions : GanttTestService alimente ou invalide la projection ; GanttLive la reprend pour fournir les données Test affichées.
' Limites : n'écrit ni dans WBS ni dans CALC et ne recalcule aucune analytics. IsCurrent constate seulement une présence en mémoire ; le dictionnaire retourné est la référence conservée, pas une copie protégée.


'===============================================================================
' DOMAINE / DOMAIN : Gantt TEST
'
' FR
' Possede la projection runtime coherente du planning TEST, indexee par ID.
' Reunit les resultats temporels du Core et les analytics calculees sur le meme
' dataset. Ne persiste aucune valeur dans WBS ou CALC.
'
' EN
' Owns the coherent runtime TEST planning projection indexed by ID.
' Combines Core temporal results with analytics computed from the same dataset.
' Persists no value to WBS or CALC.
'===============================================================================

Private gProjectionById As Object

' Construit un nouveau dictionnaire combinant les sept valeurs temporelles et de simulation avec les quatre valeurs analytiques disponibles, puis remplace la projection publiée en mémoire.
Public Sub GanttTestAnalyticsSnapshot_Set( _
    ByVal resultById As Object, _
    ByVal analyticsById As Object)

    Dim perfScope As clsPerfScope
    Dim projection As Object
    Dim idKey As Variant
    Dim resultData As Variant
    Dim analyticsData As Variant

    Set perfScope = Profiler_BeginScope("GanttTestAnalyticsSnapshot_Build", "Gantt TEST")
    Set projection = CreateObject("Scripting.Dictionary")

    If resultById Is Nothing Then
        Set gProjectionById = projection
        Exit Sub
    End If

    For Each idKey In resultById.Keys
        resultData = resultById(CStr(idKey))
        analyticsData = Array(Empty, Empty, vbNullString, vbNullString)
        If Not analyticsById Is Nothing Then
            If analyticsById.Exists(CStr(idKey)) Then analyticsData = analyticsById(CStr(idKey))
        End If

        projection(CStr(idKey)) = Array( _
            resultData(0), resultData(1), resultData(2), resultData(3), _
            resultData(4), resultData(5), resultData(6), _
            analyticsData(0), analyticsData(1), analyticsData(2), analyticsData(3))
    Next idKey

    Set gProjectionById = projection

End Sub

' Invalide la projection Test en libérant sa référence de session.
Public Sub GanttTestAnalyticsSnapshot_Clear()
    Set gProjectionById = Nothing
End Sub

' Expose la projection stockée par référence ; en son absence, renvoie un dictionnaire vide sans le publier comme état courant.
Public Function GanttTestAnalyticsSnapshot_GetProjectionById() As Object
    If gProjectionById Is Nothing Then
        Set GanttTestAnalyticsSnapshot_GetProjectionById = CreateObject("Scripting.Dictionary")
    Else
        Set GanttTestAnalyticsSnapshot_GetProjectionById = gProjectionById
    End If
End Function

' Indique uniquement qu'une projection a été publiée en mémoire, sans contrôler sa concordance avec les sources actuelles.
Public Function GanttTestAnalyticsSnapshot_IsCurrent() As Boolean
    GanttTestAnalyticsSnapshot_IsCurrent = Not gProjectionById Is Nothing
End Function

' Lit la marge totale Test d'une tâche présente dans la projection, sinon laisse le résultat vide.
Public Function GanttTestAnalyticsSnapshot_GetTotalFloat(ByVal taskId As String) As Variant
    If GanttTestAnalyticsSnapshot_HasTask(taskId) Then _
        GanttTestAnalyticsSnapshot_GetTotalFloat = gProjectionById(taskId)(7)
End Function

' Fournit la marge libre Test mémorisée pour une tâche connue.
Public Function GanttTestAnalyticsSnapshot_GetFreeFloat(ByVal taskId As String) As Variant
    If GanttTestAnalyticsSnapshot_HasTask(taskId) Then _
        GanttTestAnalyticsSnapshot_GetFreeFloat = gProjectionById(taskId)(8)
End Function

' Retourne l'indicateur Test de chemin critique ou de plus long chemin selon la colonne demandée ; les autres demandes restent vides.
Public Function GanttTestAnalyticsSnapshot_GetPathValue( _
    ByVal taskId As String, _
    ByVal pathColumnName As String) As String

    If Not GanttTestAnalyticsSnapshot_HasTask(taskId) Then Exit Function

    Select Case pathColumnName
        Case "Critical Path"
            GanttTestAnalyticsSnapshot_GetPathValue = CStr(gProjectionById(taskId)(9))
        Case "Longest Path"
            GanttTestAnalyticsSnapshot_GetPathValue = CStr(gProjectionById(taskId)(10))
    End Select

End Function

' Vérifie la présence d'une tâche sans tenter de lire un dictionnaire non initialisé.
Private Function GanttTestAnalyticsSnapshot_HasTask(ByVal taskId As String) As Boolean
    If gProjectionById Is Nothing Then Exit Function
    GanttTestAnalyticsSnapshot_HasTask = gProjectionById.Exists(taskId)
End Function
