Attribute VB_Name = "mod_GanttDependencySvg"
Option Explicit

' Nom et mission : mod_GanttDependencySvg matérialise les dépendances du Gantt dans une image SVG unique.
' Responsabilité : conserve les tracés logiques, suit les liens à reprendre et publie leur image avec ses signatures de géométrie et son cache persistant.
' Entrées : tracés fournis par le moteur de dépendances, formes de tâches présentes sur GANTT, mode de vue et échelle temporelle.
' Sorties : image des liens, cache dans __PE_SVG_CACHE, états de validité et exports de diagnostic.
' Interactions : mod_GanttDependencyRenderer fournit les tracés communs aux rendus SVG et Excel ; clsGanttDependencyRoute porte les segments ; le profileur mesure les phases.
' Limites : ne calcule ni les dates ni les règles de routage ; le rendu historique reste un recours explicite, et les contrôles de signatures ne remplacent pas une inspection visuelle complète.


'===============================================================================
' DOMAIN : Gantt dependency projection
'
' Owns the SVG materialization of canonical logical routes. The historical
' segment renderer remains the explicit fallback and retains all routing rules.
' No cache is shared between workbooks: module state belongs to ThisWorkbook.
'===============================================================================

Private Const SVG_MODE As String = "SVG"
Private Const HISTORICAL_MODE As String = "HISTORICAL"
Private Const SVG_LAYER_NAME As String = "GANTT_DEPENDENCY_SVG"
Private Const SVG_STAGING_PREFIX As String = "GANTT_DEPENDENCY_SVG_STAGING_"
Private Const SVG_MARGIN As Double = 5#
Private Const SVG_PHYSICAL_TOLERANCE As Double = 0.1
Private Const SVG_LINE_COLOR As String = "#787878"
Private Const SVG_LINE_WEIGHT As Double = 1#
Private Const SVG_ARROW_LENGTH As Double = 8#
Private Const SVG_ARROW_HALF_WIDTH As Double = 3.6
Private Const SVG_CACHE_SHEET_NAME As String = "__PE_SVG_CACHE"
Private Const SVG_CACHE_VERSION As String = "SVG_ROUTE_CACHE_V3"
Private Const SVG_CACHE_ALT_PREFIX As String = "ProjectEngineSvgCache|"
Private Const SVG_CACHE_TAG_SIGNATURE As String = "PE_SVG_CACHE_SIGNATURE"

Private gModeInitialized As Boolean
Private gRequestedMode As String
Private gActiveMode As String
Private gRoutesById As Object
Private gDirtyLinkIds As Object
Private gFullModelDirty As Boolean
Private gLastContentHash As String
' Published viewport in the existing route cache; routes remain in worksheet points.
Private gLayerCanvas As Variant
Private gLastTaskGeometrySignature As String
Private gLastTaskGeometryByShape As Object
Private gLastFallbackReason As String
Private gLayerVisible As Boolean
Private gGenerationCount As Long
Private gInsertionCount As Long
Private gFallbackCount As Long
Private gLastDirtyLinkCount As Long


' Reconnaît l'image définitive des dépendances et les images intermédiaires utilisées pendant son remplacement.
Public Function GanttDependencySvg_IsLayerName(ByVal shapeName As String) As Boolean

    GanttDependencySvg_IsLayerName = _
        (shapeName = SVG_LAYER_NAME) Or _
        (Left$(shapeName, Len(SVG_STAGING_PREFIX)) = SVG_STAGING_PREFIX)

End Function


' Enregistre le mode de rendu demandé et refuse les valeurs inconnues. Le choix historique devient immédiatement actif et masque l'image SVG existante.
Public Sub GanttDependencySvg_SetRenderMode(ByVal renderMode As String)

    Dim ws As Worksheet

    EnsureModeInitialized
    renderMode = UCase$(Trim$(renderMode))
    If renderMode <> SVG_MODE And renderMode <> HISTORICAL_MODE Then
        Err.Raise 5, "GanttDependencySvg_SetRenderMode", _
            PlanningMessageText_Format("GANTT.ERROR.UNSUPPORTED_DEPENDENCY_RENDER_MODE", _
                TextCatalog_Arguments("Mode", renderMode), TextCatalog_Arguments("Mode", renderMode))
    End If

    gRequestedMode = renderMode
    If renderMode = HISTORICAL_MODE Then
        gActiveMode = HISTORICAL_MODE
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets("GANTT")
        On Error GoTo 0
        If Not ws Is Nothing Then GanttDependencySvg_SetVisible ws, False
    End If
    Profiler_RecordOperation "GanttDependencyMode_" & renderMode, 1, 0#

End Sub


' Indique si le prochain rendu doit privilégier SVG, indépendamment du mode actuellement matérialisé.
Public Function GanttDependencySvg_IsRequested() As Boolean

    EnsureModeInitialized
    GanttDependencySvg_IsRequested = (gRequestedMode = SVG_MODE)

End Function


' Indique si l'état de rendu actif est déclaré SVG, sans inspecter l'image de la feuille.
Public Function GanttDependencySvg_IsActive() As Boolean

    EnsureModeInitialized
    GanttDependencySvg_IsActive = (gActiveMode = SVG_MODE)

End Function


' Vérifie la présence de la forme portant le nom de l'image SVG définitive sur la feuille fournie.
Public Function GanttDependencySvg_HasLayer(ByVal ws As Worksheet) As Boolean

    Dim shp As Shape

    Set shp = GetLayerShape(ws)
    GanttDependencySvg_HasLayer = Not shp Is Nothing

End Function


' Expose le mode actuellement retenu après initialisation, qui peut différer du mode demandé après un échec SVG.
Public Function GanttDependencySvg_GetActiveMode() As String

    EnsureModeInitialized
    GanttDependencySvg_GetActiveMode = gActiveMode

End Function


' Restitue le dernier motif mémorisé de refus, d'invalidation ou de recours au rendu historique.
Public Function GanttDependencySvg_GetFallbackReason() As String
    GanttDependencySvg_GetFallbackReason = gLastFallbackReason
End Function


' Prépare une seule fois l'état de session : SVG demandé, rendu historique actif et modèle à reconstruire.
Private Sub EnsureModeInitialized()

    If gModeInitialized Then Exit Sub
    gRequestedMode = SVG_MODE
    gActiveMode = HISTORICAL_MODE
    Set gDirtyLinkIds = CreateObject("Scripting.Dictionary")
    gFullModelDirty = True
    gModeInitialized = True

End Sub


' Rend obsolètes les repères de géométrie et impose une reprise complète du modèle ; les tracés peuvent être conservés sur demande.
Public Sub GanttDependencySvg_Invalidate( _
    Optional ByVal reason As String = "", _
    Optional ByVal discardRoutes As Boolean = True)

    EnsureModeInitialized

    If discardRoutes Then Set gRoutesById = Nothing
    gLastTaskGeometrySignature = vbNullString
    Set gLastTaskGeometryByShape = Nothing
    gFullModelDirty = True
    Set gDirtyLinkIds = CreateObject("Scripting.Dictionary")
    gLastDirtyLinkCount = 0

    If Len(Trim$(reason)) > 0 Then
        Profiler_RecordOperation "GanttDependencySvgInvalidation_" & reason, 1, 0#
    End If

End Sub


' Retire les signatures de l'image et remplace le contenu du cache persistant par un marqueur d'invalidation, puis invalide les tracés en mémoire.
Public Sub GanttDependencySvg_InvalidatePersistentCache( _
    ByVal ws As Worksheet, _
    Optional ByVal reason As String = "")

    Dim layer As Shape
    Dim cacheWs As Worksheet

    EnsureModeInitialized

    On Error Resume Next
    Set layer = GetLayerShape(ws)
    If Not layer Is Nothing Then
        layer.Tags.Delete SVG_CACHE_TAG_SIGNATURE
        layer.AlternativeText = ""
    End If

    Set cacheWs = GetSvgCacheSheet(False)
    If Not cacheWs Is Nothing Then
        cacheWs.Cells.Clear
        cacheWs.Range("A1").Value = "RecordType"
        cacheWs.Range("A2").Value = "INVALIDATED"
        cacheWs.Range("B2").Value = SVG_CACHE_VERSION
        cacheWs.Range("C2").Value = reason
        cacheWs.Range("D2").Value = Format$(Now, "yyyy-mm-dd hh:nn:ss")
        cacheWs.Visible = xlSheetVeryHidden
    End If
    On Error GoTo 0

    GanttDependencySvg_Invalidate reason, True
    If Len(Trim$(reason)) > 0 Then
        Profiler_RecordOperation "GanttDependencySvgPersistentInvalidation_" & reason, 1, 0#
    End If

End Sub


' Vide le registre des tracés et les repères de géométrie pour recevoir une nouvelle construction complète des dépendances.
Public Sub GanttDependencySvg_BeginFullModel()

    EnsureModeInitialized
    Set gRoutesById = CreateObject("Scripting.Dictionary")
    Set gDirtyLinkIds = CreateObject("Scripting.Dictionary")
    gLastTaskGeometrySignature = vbNullString
    Set gLastTaskGeometryByShape = Nothing
    gLastDirtyLinkCount = 0
    gFullModelDirty = True

End Sub


' Mémorise comme état attendu l'absence de liens visibles en échelle agrégée et enregistre l'échelle avec la géométrie courante ; les anciennes routes journalières peuvent rester stockées.
Public Sub GanttDependencySvg_AcceptAggregatedScaleHidden(ByVal ws As Worksheet)

    Dim cacheWs As Worksheet, metadata(1 To 2, 1 To 2) As Variant
    SetAggregatedHiddenState ws, GanttDependencySvg_CurrentTaskGeometrySignature(ws)
    ' Extend the existing cache metadata; Day routes may remain stored but hidden.
    Set cacheWs = GetSvgCacheSheet(True)
    metadata(1, 1) = "AggregatedScale"
    metadata(1, 2) = "AggregatedTaskGeometry"
    metadata(2, 1) = GetGanttTimelineScaleMode()
    metadata(2, 2) = gLastTaskGeometrySignature
    cacheWs.Range("N1:O2").Value2 = metadata
    Profiler_RecordOperation "GanttDependencySvgAggregatedScaleHidden", 1, 0#
End Sub


' Installe en mémoire un modèle SVG vide et masqué associé à la géométrie fournie, sans modifier elle-même les formes Excel.
Private Sub SetAggregatedHiddenState(ByVal ws As Worksheet, ByVal geometrySignature As String)
    EnsureModeInitialized
    Set gRoutesById = CreateObject("Scripting.Dictionary")
    Set gDirtyLinkIds = CreateObject("Scripting.Dictionary")
    gLastTaskGeometrySignature = geometrySignature
    Set gLastTaskGeometryByShape = GanttDependencySvg_BuildTaskGeometryMap(ws)
    gLastFallbackReason = vbNullString
    gFullModelDirty = False
    gLayerVisible = False
    gActiveMode = SVG_MODE
End Sub


' Remplace le tracé d'un lien dans le registre, ou le retire s'il ne contient aucun segment. Un tracé enregistré est retiré de la liste des liens à reprendre.
Public Sub GanttDependencySvg_StoreRoute(ByVal route As clsGanttDependencyRoute)

    Dim perfScope As clsPerfScope

    Set perfScope = Profiler_BeginScope("DependencySvg_RouteRegistryUpdate", "Dependency SVG")
    EnsureModeInitialized
    If route Is Nothing Then Exit Sub
    If gRoutesById Is Nothing Then Set gRoutesById = CreateObject("Scripting.Dictionary")

    If route.SegmentCount = 0 Then
        If gRoutesById.Exists(route.LinkId) Then gRoutesById.Remove route.LinkId
        Exit Sub
    End If

    If gRoutesById.Exists(route.LinkId) Then
        Set gRoutesById(route.LinkId) = route
    Else
        gRoutesById.Add route.LinkId, route
    End If

    If Not gDirtyLinkIds Is Nothing Then
        If gDirtyLinkIds.Exists(route.LinkId) Then gDirtyLinkIds.Remove route.LinkId
    End If

End Sub


' Indique si le registre en mémoire contient au moins un tracé de dépendance.
Public Function GanttDependencySvg_HasRoutes() As Boolean

    GanttDependencySvg_HasRoutes = Not gRoutesById Is Nothing
    If GanttDependencySvg_HasRoutes Then GanttDependencySvg_HasRoutes = (gRoutesById.Count > 0)

End Function


' Recherche un lien précis dans le registre des tracés déjà construits.
Public Function GanttDependencySvg_HasRoute(ByVal linkId As String) As Boolean

    If gRoutesById Is Nothing Then Exit Function
    GanttDependencySvg_HasRoute = gRoutesById.Exists(linkId)

End Function


' Demande la reconstruction si le registre est absent, si le modèle entier est invalidé ou si ce lien est marqué à reprendre.
Public Function GanttDependencySvg_ShouldRebuildRoute(ByVal linkId As String) As Boolean

    If gRoutesById Is Nothing Then
        GanttDependencySvg_ShouldRebuildRoute = True
    ElseIf gFullModelDirty Then
        GanttDependencySvg_ShouldRebuildRoute = True
    ElseIf gDirtyLinkIds Is Nothing Then
        GanttDependencySvg_ShouldRebuildRoute = False
    Else
        GanttDependencySvg_ShouldRebuildRoute = gDirtyLinkIds.Exists(linkId)
    End If

End Function


' Supprime les tracés qui ne correspondent plus aux liens attendus et marque les liens modifiés pour leur reconstruction.
Public Sub GanttDependencySvg_ReconcileRouteIds( _
    ByVal expectedRouteIds As Object, _
    ByVal changedRouteIds As Object)

    Dim routeId As Variant
    Dim staleIds As Collection
    Dim staleId As Variant

    EnsureModeInitialized
    If gRoutesById Is Nothing Then Exit Sub
    Set staleIds = New Collection

    For Each routeId In gRoutesById.Keys
        If expectedRouteIds Is Nothing Then
            staleIds.Add CStr(routeId)
        ElseIf Not expectedRouteIds.Exists(CStr(routeId)) Then
            staleIds.Add CStr(routeId)
        End If
    Next routeId

    For Each staleId In staleIds
        gRoutesById.Remove CStr(staleId)
    Next staleId

    If Not changedRouteIds Is Nothing Then GanttDependencySvg_MarkLinksDirty changedRouteIds
    Profiler_RecordOperation "GanttDependencySvgRoutesRemoved", staleIds.Count, 0#

End Sub


' Ajoute les identifiants fournis à l'ensemble des liens dont le tracé doit être recalculé.
Public Sub GanttDependencySvg_MarkLinksDirty(ByVal linkIds As Object)

    Dim linkId As Variant

    EnsureModeInitialized
    If gDirtyLinkIds Is Nothing Then Set gDirtyLinkIds = CreateObject("Scripting.Dictionary")
    If linkIds Is Nothing Then Exit Sub

    For Each linkId In linkIds.Keys
        gDirtyLinkIds(CStr(linkId)) = True
    Next linkId
    gLastDirtyLinkCount = linkIds.Count

    Profiler_RecordOperation "GanttDependencySvgLinksDirty", linkIds.Count, 0#

End Sub


' Autorise la réutilisation de l'image journalière seulement si les tracés, les flèches, la géométrie des tâches et les dimensions de l'image restent compatibles. Réaffiche alors cette image et active le mode SVG.
Public Function GanttDependencySvg_CanReuseVisibleDayLayer(ByVal ws As Worksheet) As Boolean

    Dim shp As Shape

    EnsureModeInitialized
    If gRequestedMode <> SVG_MODE Then Exit Function
    If gFullModelDirty Then Exit Function
    If Not gDirtyLinkIds Is Nothing Then
        If gDirtyLinkIds.Count > 0 Then Exit Function
    End If
    If Not GanttDependencySvg_HasRoutes() Then Exit Function
    If Not IsArray(gLayerCanvas) Then Exit Function
    If Not GanttDependencySvg_IsTaskGeometryCurrent(ws) Then
        gFullModelDirty = True
        gLastFallbackReason = "TaskGeometryChangedRequiresRouteRebuild"
        Profiler_RecordOperation "GanttDependencySvgTaskGeometryInvalidations", 1, 0#
        Exit Function
    End If
    If Not GanttDependencySvg_AllRoutesHaveTerminalArrow() Then Exit Function

    Set shp = GetLayerShape(ws)
    If shp Is Nothing Then Exit Function
    If Not GanttDependencySvg_IsLayerPhysicalStateCurrent(ws) Then
        gLastFallbackReason = "SvgLayerPhysicalStateMismatch"
        Profiler_RecordOperation "GanttDependencySvgPhysicalInvalidations", 1, 0#
        Exit Function
    End If

    GanttDependencySvg_SetVisible ws, (GetGanttViewMode() <> "SUMMARY")
    gActiveMode = SVG_MODE
    Profiler_RecordOperation "GanttDependencySvgDayReuse", 1, 0#
    GanttDependencySvg_CanReuseVisibleDayLayer = True

End Function


' Expose la longueur et la demi-largeur utilisées pour dessiner les pointes de flèche SVG.
Public Function GanttDependencySvg_ArrowheadDimensions() As Variant

    Dim outArr(1 To 1, 1 To 2) As Variant

    outArr(1, 1) = SVG_ARROW_LENGTH
    outArr(1, 2) = SVG_ARROW_HALF_WIDTH
    GanttDependencySvg_ArrowheadDimensions = outArr

End Function


' Place l'image SVG visible au premier plan si elle est recouverte par d'autres formes.
Public Sub GanttDependencySvg_EnsureFrontLayer(ByVal ws As Worksheet)

    Dim shp As Shape

    If ws Is Nothing Then Exit Sub
    Set shp = GetLayerShape(ws)
    If shp Is Nothing Then Exit Sub
    If shp.Visible <> msoTrue Then Exit Sub
    If shp.ZOrderPosition <> ws.Shapes.Count Then shp.ZOrder msoBringToFront

End Sub


' Enregistre un modèle sans dépendance en supprimant l'image et en marquant le cache vide. Une erreur laisse le modèle à reconstruire.
Public Sub GanttDependencySvg_AcceptEmptyModel(ByVal ws As Worksheet)

    Dim layer As Shape
    Dim cacheWs As Worksheet

    EnsureModeInitialized
    On Error GoTo Failed

    Set gRoutesById = CreateObject("Scripting.Dictionary")
    Set gDirtyLinkIds = CreateObject("Scripting.Dictionary")
    gLastTaskGeometrySignature = GanttDependencySvg_CurrentTaskGeometrySnapshot(ws, gLastTaskGeometryByShape)
    If Len(gLastTaskGeometrySignature) = 0 Then GoTo Failed

    Set layer = GetLayerShape(ws)
    If Not layer Is Nothing Then layer.Delete

    Set cacheWs = GetSvgCacheSheet(False)
    If Not cacheWs Is Nothing Then
        cacheWs.Cells.Clear
        cacheWs.Range("A1").Value = "RecordType"
        cacheWs.Range("A2").Value = "EMPTY"
        cacheWs.Range("B2").Value = SVG_CACHE_VERSION
        cacheWs.Visible = xlSheetVeryHidden
    End If

    gLastContentHash = vbNullString
    gLayerCanvas = Empty
    gLastFallbackReason = vbNullString
    gLastDirtyLinkCount = 0
    gFullModelDirty = False
    gLayerVisible = False
    gActiveMode = SVG_MODE
    Profiler_RecordOperation "GanttDependencySvgEmptyModelsAccepted", 1, 0#
    Exit Sub

Failed:
    gFullModelDirty = True
    gLastFallbackReason = "EmptyModelCommitError_" & CStr(Err.Number)

End Sub


' Affiche ou masque l'image SVG existante et mémorise sa visibilité, sans la créer ni recalculer ses tracés.
Public Sub GanttDependencySvg_SetVisible(ByVal ws As Worksheet, ByVal makeVisible As Boolean)

    Dim shp As Shape
    Dim target As MsoTriState

    Set shp = GetLayerShape(ws)
    If shp Is Nothing Then Exit Sub

    target = IIf(makeVisible, msoTrue, msoFalse)
    If shp.Visible <> target Then shp.Visible = target
    gLayerVisible = makeVisible

End Sub


' Recharge les tracés persistés après contrôle de version, d'échelle, de signatures et de structure. L'acceptation optionnelle d'une géométrie de tâches ancienne laisse le modèle à reconstruire.
Public Function GanttDependencySvg_TryHydratePersistentCache( _
    ByVal ws As Worksheet, _
    Optional ByVal allowStaleTaskGeometry As Boolean = False) As Boolean

    Dim perfScope As clsPerfScope
    Dim layer As Shape
    Dim cacheWs As Worksheet
    Dim arr As Variant
    Dim rowIndex As Long
    Dim rowCount As Long
    Dim signature As String
    Dim layerSignature As String
    Dim contentHash As String
    Dim routeById As Object
    Dim route As clsGanttDependencyRoute
    Dim linkId As String
    Dim segmentCount As Long
    Dim taskGeometrySignature As String
    Dim currentTaskGeometrySignature As String
    Dim staleTaskGeometry As Boolean
    Dim canvas As Variant

    Set perfScope = Profiler_BeginScope("GanttDependencySvg_HydrateCache", "Dependency SVG")
    EnsureModeInitialized
    On Error GoTo Failed

    If gRequestedMode <> SVG_MODE Then Exit Function
    If IsAggregatedScaleMode() Then
        Set cacheWs = GetSvgCacheSheet(False)
        If cacheWs Is Nothing Then Exit Function
        arr = cacheWs.Range("N1:O2").Value2
        If CStr(arr(1, 1)) <> "AggregatedScale" Or CStr(arr(1, 2)) <> "AggregatedTaskGeometry" Then Exit Function
        If CStr(arr(2, 1)) <> GetGanttTimelineScaleMode() Then Exit Function
        taskGeometrySignature = CStr(arr(2, 2))
        If Len(taskGeometrySignature) = 0 Then Exit Function
        If taskGeometrySignature <> GanttDependencySvg_CurrentTaskGeometrySignature(ws) Then Exit Function
        Set layer = GetLayerShape(ws)
        If Not layer Is Nothing Then
            If layer.Visible <> msoFalse Then Exit Function
        End If
        SetAggregatedHiddenState ws, taskGeometrySignature
        Profiler_RecordOperation "GanttDependencySvgAggregatedCacheHydrated", 1, 0#
        GanttDependencySvg_TryHydratePersistentCache = True
        Exit Function
    End If
    Set layer = GetLayerShape(ws)
    If layer Is Nothing Then Exit Function

    layerSignature = GetLayerCacheSignature(layer)
    If Len(layerSignature) = 0 Then Exit Function

    Set cacheWs = GetSvgCacheSheet(False)
    If cacheWs Is Nothing Then Exit Function
    If cacheWs.UsedRange.Rows.Count < 3 Then Exit Function

    arr = cacheWs.UsedRange.Value
    If Not IsArray(arr) Then Exit Function
    rowCount = UBound(arr, 1)
    If CStr(arr(2, 1)) <> "META" Then Exit Function
    If CStr(arr(2, 2)) <> SVG_CACHE_VERSION Then Exit Function
    If CStr(arr(2, 6)) <> GetGanttTimelineScaleMode() Then Exit Function

    signature = CStr(arr(2, 3))
    contentHash = CStr(arr(2, 4))
    If Len(signature) = 0 Or signature <> layerSignature Then Exit Function
    If UBound(arr, 2) >= 9 Then taskGeometrySignature = CStr(arr(2, 9))
    If Len(taskGeometrySignature) = 0 Then
        gLastFallbackReason = "SvgCacheMissingTaskGeometrySignature"
        Exit Function
    End If
    currentTaskGeometrySignature = GanttDependencySvg_CurrentTaskGeometrySignature(ws)
    If taskGeometrySignature <> currentTaskGeometrySignature Then
        If allowStaleTaskGeometry Then
            staleTaskGeometry = True
            Profiler_RecordOperation "GanttDependencySvgCacheHydratedWithStaleTaskGeometry", 1, 0#
        Else
            gLastFallbackReason = "SvgCacheTaskGeometrySignatureMismatch"
            Exit Function
        End If
    End If
    If Len(currentTaskGeometrySignature) = 0 Then
        gLastFallbackReason = "SvgCacheTaskGeometrySignatureMismatch"
        Exit Function
    End If

    Set routeById = CreateObject("Scripting.Dictionary")
    For rowIndex = 3 To rowCount
        If CStr(arr(rowIndex, 1)) = "ROUTE" Then
            If CStr(arr(rowIndex, 2)) <> SVG_CACHE_VERSION Then Exit Function
            linkId = CStr(arr(rowIndex, 3))
            If Len(linkId) > 0 Then
                If routeById.Exists(linkId) Then
                    Set route = routeById(linkId)
                    If route.PredId <> CStr(arr(rowIndex, 4)) Or route.SuccId <> CStr(arr(rowIndex, 5)) Then Exit Function
                    If route.LinkType <> CStr(arr(rowIndex, 6)) Or route.Lag <> SvgCacheNumber(arr(rowIndex, 7)) Then Exit Function
                Else
                    Set route = New clsGanttDependencyRoute
                    route.Initialize linkId, CStr(arr(rowIndex, 4)), CStr(arr(rowIndex, 5)), _
                        CStr(arr(rowIndex, 6)), SvgCacheNumber(arr(rowIndex, 7))
                    routeById.Add linkId, route
                End If
                If SvgCacheNumber(arr(rowIndex, 8)) <> route.SegmentCount + 1 Then Exit Function
                route.AddSegment _
                    SvgCacheNumber(arr(rowIndex, 9)), _
                    SvgCacheNumber(arr(rowIndex, 10)), _
                    SvgCacheNumber(arr(rowIndex, 11)), _
                    SvgCacheNumber(arr(rowIndex, 12)), _
                    SvgParseBoolean(arr(rowIndex, 13))
                segmentCount = segmentCount + 1
            End If
        End If
    Next rowIndex

    If routeById.Count = 0 Or segmentCount = 0 Then Exit Function
    If SvgCacheNumber(arr(2, 7)) <> routeById.Count Or SvgCacheNumber(arr(2, 8)) <> segmentCount Then Exit Function
    ' Validate with the same signature used when persisting routes, before publication.
    If UBound(arr, 2) < 13 Then Exit Function
    If Not IsNumeric(arr(2, 10)) Or Not IsNumeric(arr(2, 11)) Or _
       Not IsNumeric(arr(2, 12)) Or Not IsNumeric(arr(2, 13)) Then Exit Function
    canvas = Array(SvgCacheNumber(arr(2, 10)), SvgCacheNumber(arr(2, 11)), _
        SvgCacheNumber(arr(2, 12)), SvgCacheNumber(arr(2, 13)))
    If canvas(2) <= 0 Or canvas(3) <= 0 Then Exit Function
    If BuildRouteSnapshotSignature(contentHash, routeById, canvas) <> signature Then
        gLastFallbackReason = "SvgCacheRouteSignatureMismatch"
        Exit Function
    End If

    Set gRoutesById = routeById
    Set gDirtyLinkIds = CreateObject("Scripting.Dictionary")
    gFullModelDirty = staleTaskGeometry
    gLastContentHash = contentHash
    gLayerCanvas = canvas
    gLastTaskGeometrySignature = taskGeometrySignature
    Set gLastTaskGeometryByShape = GanttDependencySvg_BuildTaskGeometryMap(ws)
    gLastFallbackReason = ""
    gActiveMode = SVG_MODE
    GanttDependencySvg_SetVisible ws, (GetGanttViewMode() <> "SUMMARY")

    Profiler_RecordOperation "GanttDependencySvgCacheHydrated", routeById.Count, 0#
    Profiler_RecordOperation "GanttDependencySvgCacheHydratedSegments", segmentCount, 0#
    GanttDependencySvg_TryHydratePersistentCache = True
    Exit Function

Failed:
    Profiler_RecordOperation "GanttDependencySvgCacheHydrateFailed", 1, 0#

End Function


' Publie les tracés en réutilisant l'image inchangée ou en insérant une nouvelle image, puis persiste le cache. Bloque les reprises locales qui ne couvrent pas les changements de géométrie et mémorise tout échec de publication.
Public Function GanttDependencySvg_TryCommit( _
    ByVal ws As Worksheet, _
    Optional ByVal affectedIds As Object = Nothing, _
    Optional ByVal rowById As Object = Nothing, _
    Optional ByVal rebuiltLinks As Object = Nothing) As Boolean

    Dim perfScope As clsPerfScope
    Dim stageScope As clsPerfScope
    Dim finalizeScope As clsPerfScope
    Dim svgText As String
    Dim tempPath As String
    Dim contentHash As String
    Dim minX As Double
    Dim minY As Double
    Dim maxX As Double
    Dim maxY As Double
    Dim layerWidth As Double
    Dim layerHeight As Double
    Dim oldLayer As Shape
    Dim newLayer As Shape
    Dim stagingName As String
    Dim cacheSignature As String
    Dim taskGeometrySignature As String
    Dim taskGeometryByShape As Object
    Dim dirtyRouteCount As Long
    Dim cleanRouteCount As Long
    Dim canvas As Variant, observedCanvas As Variant
    Dim insertionAttempt As Long, stagedSvgText As String

    Set perfScope = Profiler_BeginScope("GanttDependencySvg_TryCommit", "Dependency SVG")
    EnsureModeInitialized
    On Error GoTo Failed

    If gRequestedMode <> SVG_MODE Then
        gLastFallbackReason = "HistoricalModeRequested"
        Exit Function
    End If
    If Not GanttDependencySvg_HasRoutes() Then
        gLastFallbackReason = "NoLogicalRoutes"
        Exit Function
    End If

    dirtyRouteCount = gLastDirtyLinkCount
    cleanRouteCount = gRoutesById.Count - dirtyRouteCount
    If cleanRouteCount < 0 Then cleanRouteCount = 0
    Profiler_RecordOperation "DependencySvgRoutesDirtyAtCommit", dirtyRouteCount, 0#
    Profiler_RecordOperation "DependencySvgRoutesCleanAtCommit", cleanRouteCount, 0#

    Set stageScope = Profiler_BeginScope("DependencySvg_SerializeDocument", "Dependency SVG")
    svgText = BuildSvgDocument(minX, minY, maxX, maxY)
    Set stageScope = Nothing
    If Len(svgText) = 0 Then
        gLastFallbackReason = "EmptySvg"
        Exit Function
    End If

    Set finalizeScope = Profiler_BeginScope("DependencySvg_FinalizeState", "Dependency SVG")
    Set stageScope = Profiler_BeginScope("DependencySvg_HashSvgText", "Dependency SVG")
    contentHash = StableTextHash(svgText)
    Set stageScope = Nothing
    Set stageScope = Profiler_BeginScope("DependencySvg_TaskGeometrySignature", "Dependency SVG")
    taskGeometrySignature = GanttDependencySvg_CurrentTaskGeometrySnapshot(ws, taskGeometryByShape)
    Set stageScope = Nothing
    If Not affectedIds Is Nothing Then
        If Not GanttDependencySvg_IsRebuildCoverageComplete( _
            taskGeometryByShape, affectedIds, rowById, rebuiltLinks) Then
            gFullModelDirty = True
            gLastFallbackReason = "LocalRouteCoverageIncomplete"
            Profiler_RecordOperation "GanttDependencySvgStaleGeometryBlocked", 1, 0#
            Exit Function
        End If
    End If
    Set finalizeScope = Nothing
    Set stageScope = Profiler_BeginScope("DependencySvg_FindExistingPicture", "Dependency SVG")
    Set oldLayer = GetLayerShape(ws)
    Set stageScope = Nothing
    If Not oldLayer Is Nothing Then
        If contentHash = gLastContentHash And IsArray(gLayerCanvas) Then
            If Len(gLastTaskGeometrySignature) > 0 Then
                If gLastTaskGeometrySignature <> taskGeometrySignature Then
                    If Not GanttDependencySvg_IsRebuildCoverageComplete( _
                        taskGeometryByShape, affectedIds, rowById, rebuiltLinks) Then
                        gFullModelDirty = True
                        gLastFallbackReason = "TaskGeometryChangedWithoutRouteRebuild"
                        Profiler_RecordOperation "GanttDependencySvgStaleGeometryBlocked", 1, 0#
                        Exit Function
                    End If
                    Profiler_RecordOperation "GanttDependencySvgUnchangedRoutesGeometryCovered", 1, 0#
                End If
            End If
            If Not GanttDependencySvg_IsLayerPhysicalStateCurrent(ws) Then GoTo StageNewLayer
            gFullModelDirty = False
            Set gDirtyLinkIds = CreateObject("Scripting.Dictionary")
            gLastDirtyLinkCount = 0
            gLayerVisible = (GetGanttViewMode() <> "SUMMARY")
            gActiveMode = SVG_MODE
            gLastTaskGeometrySignature = taskGeometrySignature
            Set gLastTaskGeometryByShape = taskGeometryByShape
            cacheSignature = BuildRouteSnapshotSignature(contentHash)
            ApplyLayerCacheSignature oldLayer, cacheSignature
            Set stageScope = Profiler_BeginScope("DependencySvg_PersistCache", "Dependency SVG")
            SavePersistentRouteCache ws, contentHash, cacheSignature
            Set stageScope = Nothing
            Profiler_RecordOperation "GanttDependencySvgUnchanged", 1, 0#
            GanttDependencySvg_TryCommit = True
            Exit Function
        End If
    End If

StageNewLayer:
    layerWidth = maxX - minX
    layerHeight = maxY - minY
    If layerWidth < 1# Then layerWidth = 1#
    If layerHeight < 1# Then layerHeight = 1#

    canvas = Array(minX, minY, layerWidth, layerHeight)
    stagedSvgText = svgText
    stagingName = SVG_STAGING_PREFIX & CStr(gGenerationCount + 1)
    ' Preserve absolute routes when Excel quantizes the image frame at the active DPI.
    For insertionAttempt = 1 To 3
        Set stageScope = Profiler_BeginScope("DependencySvg_WriteTempFile", "Dependency SVG")
        tempPath = WriteSvgTempFile(stagedSvgText)
        Set stageScope = Nothing
        Set stageScope = Profiler_BeginScope("DependencySvg_AddPicture", "Dependency SVG")
        Set newLayer = ws.Shapes.AddPicture( _
            tempPath, msoFalse, msoTrue, _
            minX, minY, layerWidth, layerHeight)
        gInsertionCount = gInsertionCount + 1
        Set stageScope = Nothing
        Set stageScope = Profiler_BeginScope("DependencySvg_PositionPicture", "Dependency SVG")
        newLayer.Name = stagingName
        newLayer.LockAspectRatio = msoFalse
        newLayer.Placement = xlFreeFloating
        newLayer.Visible = msoFalse
        Set stageScope = Nothing
        observedCanvas = Array(CDbl(newLayer.Left), CDbl(newLayer.Top), _
            CDbl(newLayer.Width), CDbl(newLayer.Height))
        If CanvasBoundsMatch(observedCanvas, canvas) Then Exit For
        newLayer.Delete
        Set newLayer = Nothing
        DeleteTempFile tempPath
        canvas = observedCanvas
        stagedSvgText = BuildCalibratedSvgDocument(svgText, minX, minY, canvas)
    Next insertionAttempt
    If newLayer Is Nothing Then Err.Raise 5, "GanttDependencySvg_TryCommit", "SvgCanvasUnstable"
    cacheSignature = BuildRouteSnapshotSignature(contentHash, gRoutesById, canvas)

    Set stageScope = Profiler_BeginScope("DependencySvg_DeleteExistingPicture", "Dependency SVG")
    If Not oldLayer Is Nothing Then oldLayer.Delete
    Set stageScope = Nothing
    Set stageScope = Profiler_BeginScope("DependencySvg_PositionPicture", "Dependency SVG")
    newLayer.Name = SVG_LAYER_NAME
    ApplyLayerCacheSignature newLayer, cacheSignature
    newLayer.Visible = msoTrue
    If GetGanttViewMode() = "SUMMARY" Then newLayer.Visible = msoFalse
    Set stageScope = Nothing

    Set stageScope = Profiler_BeginScope("DependencySvg_CleanupTempResources", "Dependency SVG")
    DeleteHistoricalSegments ws
    Set stageScope = Nothing
    Set stageScope = Profiler_BeginScope("DependencySvg_FinalizeState", "Dependency SVG")
    gGenerationCount = gGenerationCount + 1
    gLastContentHash = contentHash
    gLayerCanvas = canvas
    gLastTaskGeometrySignature = taskGeometrySignature
    Set gLastTaskGeometryByShape = taskGeometryByShape
    gLastFallbackReason = ""
    gFullModelDirty = False
    Set gDirtyLinkIds = CreateObject("Scripting.Dictionary")
    gLastDirtyLinkCount = 0
    gLayerVisible = (newLayer.Visible = msoTrue)
    gActiveMode = SVG_MODE
    Set stageScope = Nothing
    Set stageScope = Profiler_BeginScope("DependencySvg_PersistCache", "Dependency SVG")
    SavePersistentRouteCache ws, contentHash, cacheSignature
    Set stageScope = Nothing

    Profiler_RecordOperation "GanttDependencySvgLayersGenerated", 1, 0#
    Profiler_RecordOperation "GanttDependencySvgBytes", Len(svgText), 0#
    Profiler_RecordOperation "GanttDependencySvgRoutes", gRoutesById.Count, 0#
    GanttDependencySvg_TryCommit = True

CleanExit:
    Set stageScope = Profiler_BeginScope("DependencySvg_CleanupTempResources", "Dependency SVG")
    DeleteTempFile tempPath
    Set stageScope = Nothing
    Exit Function

Failed:
    GanttDependencySvg_TryCommit = False
    gFallbackCount = gFallbackCount + 1
    gLastFallbackReason = "SvgCommitError_" & CStr(Err.Number)
    gActiveMode = HISTORICAL_MODE
    Profiler_RecordOperation "GanttDependencySvgFallback_" & gLastFallbackReason, 1, 0#
    On Error Resume Next
    If Not newLayer Is Nothing Then newLayer.Delete
    If Not oldLayer Is Nothing Then oldLayer.Visible = msoFalse
    On Error GoTo 0
    GoTo CleanExit

End Function


' Vérifie que chaque forme de tâche modifiée appartient au périmètre local et que tous les liens incidents conservés ont été reconstruits.
Private Function GanttDependencySvg_IsRebuildCoverageComplete( _
    ByVal currentByShape As Object, ByVal affectedIds As Object, _
    ByVal rowById As Object, ByVal rebuiltLinks As Object) As Boolean

    Dim rowToId As Object, changedIds As Object, allNames As Object
    Dim key As Variant, shapeName As String, suffix As String, taskId As String
    Dim route As clsGanttDependencyRoute, changed As Boolean
    If currentByShape Is Nothing Or gLastTaskGeometryByShape Is Nothing Then Exit Function
    If affectedIds Is Nothing Or rowById Is Nothing Or rebuiltLinks Is Nothing Then Exit Function
    If Not gDirtyLinkIds Is Nothing Then
        If gDirtyLinkIds.Count > 0 Then Exit Function
    End If
    Set rowToId = CreateObject("Scripting.Dictionary")
    Set changedIds = CreateObject("Scripting.Dictionary")
    Set allNames = CreateObject("Scripting.Dictionary")
    For Each key In rowById.Keys
        rowToId(CStr(CLng(rowById(key)) - 4)) = CStr(key)
    Next key
    For Each key In currentByShape.Keys
        allNames(CStr(key)) = True
    Next key
    For Each key In gLastTaskGeometryByShape.Keys
        allNames(CStr(key)) = True
    Next key
    For Each key In allNames.Keys
        shapeName = CStr(key)
        changed = True
        If currentByShape.Exists(shapeName) And gLastTaskGeometryByShape.Exists(shapeName) Then
            changed = (CStr(currentByShape(shapeName)) <> CStr(gLastTaskGeometryByShape(shapeName)))
        End If
        If changed Then
            If Left$(shapeName, 5) = "TASK_" Then
                suffix = Mid$(shapeName, 6)
            ElseIf Left$(shapeName, 4) = "SUM_" Then
                suffix = Mid$(shapeName, 5)
            ElseIf Left$(shapeName, 3) = "MS_" Then
                suffix = Mid$(shapeName, 4)
            Else
                Exit Function
            End If
            suffix = Split(suffix, "_")(0)
            If Not rowToId.Exists(suffix) Then Exit Function
            taskId = CStr(rowToId(suffix))
            If Not affectedIds.Exists(taskId) Then Exit Function
            changedIds(taskId) = True
        End If
    Next key
    For Each key In gRoutesById.Keys
        Set route = gRoutesById(key)
        If changedIds.Exists(route.PredId) Or changedIds.Exists(route.SuccId) Then
            If Not rebuiltLinks.Exists(CStr(key)) Then Exit Function
        End If
    Next key
    GanttDependencySvg_IsRebuildCoverageComplete = True
End Function


' Masque SVG et déclare le rendu historique actif en conservant le motif fourni ; ne dessine pas les segments historiques.
Public Sub GanttDependencySvg_ActivateHistorical(ByVal ws As Worksheet, Optional ByVal reason As String = "")

    EnsureModeInitialized
    GanttDependencySvg_SetVisible ws, False
    gActiveMode = HISTORICAL_MODE
    If Len(reason) > 0 Then
        gLastFallbackReason = reason
        Profiler_RecordOperation "GanttDependencySvgFallback_" & reason, 1, 0#
    End If

End Sub


' Accepte la géométrie courante comme référence seulement si les segments historiques correspondent aux tracés en mémoire.
Public Sub GanttDependencySvg_AcceptHistoricalProjection(ByVal ws As Worksheet)
    If gActiveMode <> HISTORICAL_MODE Then Exit Sub
    If Not GanttDependency_HistoricalRoutesAreCurrent(ws, gRoutesById, False) Then Exit Sub
    gLastTaskGeometrySignature = GanttDependencySvg_CurrentTaskGeometrySignature(ws)
    Set gLastTaskGeometryByShape = GanttDependencySvg_BuildTaskGeometryMap(ws)
    gFullModelDirty = False
End Sub


' Donne le nombre de liens représentés dans le registre en mémoire, sans compter les formes Excel.
Public Function GanttDependencySvg_RouteCount() As Long
    If Not gRoutesById Is Nothing Then GanttDependencySvg_RouteCount = gRoutesById.Count
End Function


' Additionne les segments de tous les tracés enregistrés pour dimensionner les exports et le cache.
Public Function GanttDependencySvg_SegmentCount() As Long

    Dim routeId As Variant
    Dim route As clsGanttDependencyRoute

    If gRoutesById Is Nothing Then Exit Function
    For Each routeId In gRoutesById.Keys
        Set route = gRoutesById(CStr(routeId))
        GanttDependencySvg_SegmentCount = GanttDependencySvg_SegmentCount + route.SegmentCount
    Next routeId

End Function


' Calcule une empreinte de la géométrie et de la visibilité actuelles des formes de tâches, de synthèses et de jalons.
Public Function GanttDependencySvg_CurrentTaskGeometrySignature(ByVal ws As Worksheet) As String

    Dim shapeValues As Object

    GanttDependencySvg_CurrentTaskGeometrySignature = GanttDependencySvg_CurrentTaskGeometrySnapshot(ws, shapeValues)

End Function


' Produit ensemble la carte des formes et son empreinte stable ; distingue une géométrie vide d'une lecture impossible.
Private Function GanttDependencySvg_CurrentTaskGeometrySnapshot( _
    ByVal ws As Worksheet, _
    ByRef shapeValues As Object) As String

    Dim keys As Variant
    Dim key As Variant
    Dim textValue As String

    If ws Is Nothing Then Exit Function

    On Error GoTo Failed
    Set shapeValues = GanttDependencySvg_BuildTaskGeometryMap(ws)
    If shapeValues Is Nothing Then GoTo Failed

    If shapeValues.Count = 0 Then
        GanttDependencySvg_CurrentTaskGeometrySnapshot = "TASK_GEOMETRY|EMPTY"
        Exit Function
    End If

    keys = SortedDictionaryKeys(shapeValues)
    For Each key In keys
        textValue = textValue & "|" & CStr(shapeValues(CStr(key)))
    Next key

    GanttDependencySvg_CurrentTaskGeometrySnapshot = "TASK_GEOMETRY|" & StableTextHash(textValue)
    Exit Function

Failed:
    GanttDependencySvg_CurrentTaskGeometrySnapshot = vbNullString

End Function


' Relève par nom les positions, dimensions et visibilités des formes TASK_, SUM_ et MS_ ; renvoie Nothing si la lecture échoue.
Private Function GanttDependencySvg_BuildTaskGeometryMap(ByVal ws As Worksheet) As Object

    Dim shapeValues As Object
    Dim shp As Shape
    Dim shapeName As String
    Dim i As Long

    If ws Is Nothing Then Exit Function

    Set shapeValues = CreateObject("Scripting.Dictionary")
    On Error GoTo Failed
    For i = 1 To ws.Shapes.Count
        Set shp = ws.Shapes(i)
        shapeName = CStr(shp.Name)
        If IsTaskGeometrySignatureShape(shapeName) Then
            shapeValues(shapeName) = shapeName & "|" & _
                SvgNumber(CDbl(shp.Left)) & "|" & _
                SvgNumber(CDbl(shp.Top)) & "|" & _
                SvgNumber(CDbl(shp.Width)) & "|" & _
                SvgNumber(CDbl(shp.Height)) & "|" & _
                SvgBoolToken(shp.Visible = msoTrue)
        End If
    Next i

    Set GanttDependencySvg_BuildTaskGeometryMap = shapeValues
    Exit Function

Failed:
    Set GanttDependencySvg_BuildTaskGeometryMap = Nothing

End Function


' Détecte la disparition ou la modification d'une forme déjà connue dans la dernière géométrie acceptée ; ne signale pas une forme nouvellement apparue.
Private Function GanttDependencySvg_ShapeGeometryChanged( _
    ByVal shapeName As String, _
    ByVal currentByShape As Object) As Boolean

    If Len(shapeName) = 0 Then Exit Function
    If currentByShape Is Nothing Then Exit Function
    If gLastTaskGeometryByShape Is Nothing Then Exit Function

    If Not gLastTaskGeometryByShape.Exists(shapeName) Then Exit Function
    If Not currentByShape.Exists(shapeName) Then
        GanttDependencySvg_ShapeGeometryChanged = True
        Exit Function
    End If

    GanttDependencySvg_ShapeGeometryChanged = _
        (CStr(gLastTaskGeometryByShape(shapeName)) <> CStr(currentByShape(shapeName)))

End Function


' Compare l'empreinte physique actuelle des tâches à celle du dernier état accepté, en refusant les signatures absentes.
Public Function GanttDependencySvg_IsTaskGeometryCurrent(ByVal ws As Worksheet) As Boolean

    Dim currentSignature As String

    If Len(gLastTaskGeometrySignature) = 0 Then Exit Function
    currentSignature = GanttDependencySvg_CurrentTaskGeometrySignature(ws)
    If Len(currentSignature) = 0 Then Exit Function
    GanttDependencySvg_IsTaskGeometryCurrent = (currentSignature = gLastTaskGeometrySignature)

End Function


' Contrôle la présence, la visibilité et les dimensions attendues de l'image selon les tracés, l'échelle et la vue de synthèse.
Public Function GanttDependencySvg_IsLayerPhysicalStateCurrent(ByVal ws As Worksheet) As Boolean

    Dim layer As Shape
    Dim expectedLeft As Double
    Dim expectedTop As Double
    Dim expectedWidth As Double
    Dim expectedHeight As Double

    EnsureModeInitialized
    If ws Is Nothing Then Exit Function
    If IsAggregatedScaleMode() Then
        Set layer = GetLayerShape(ws)
        If layer Is Nothing Then
            GanttDependencySvg_IsLayerPhysicalStateCurrent = True
        Else
            GanttDependencySvg_IsLayerPhysicalStateCurrent = (layer.Visible = msoFalse)
        End If
        Exit Function
    End If
    If Not gRoutesById Is Nothing Then
        If gRoutesById.Count = 0 And Not gFullModelDirty Then
            Set layer = GetLayerShape(ws)
            GanttDependencySvg_IsLayerPhysicalStateCurrent = (layer Is Nothing)
            Exit Function
        End If
    End If
    If Not GanttDependencySvg_TryGetExpectedLayerBounds( _
        expectedLeft, expectedTop, expectedWidth, expectedHeight) Then Exit Function

    Set layer = GetLayerShape(ws)
    If layer Is Nothing Then Exit Function
    If GetGanttViewMode() = "SUMMARY" Then
        If layer.Visible <> msoFalse Then Exit Function
    Else
        If layer.Visible <> msoTrue Then Exit Function
    End If
    If Abs(CDbl(layer.Left) - expectedLeft) > SVG_PHYSICAL_TOLERANCE Then Exit Function
    If Abs(CDbl(layer.Top) - expectedTop) > SVG_PHYSICAL_TOLERANCE Then Exit Function
    If Abs(CDbl(layer.Width) - expectedWidth) > SVG_PHYSICAL_TOLERANCE Then Exit Function
    If Abs(CDbl(layer.Height) - expectedHeight) > SVG_PHYSICAL_TOLERANCE Then Exit Function

    GanttDependencySvg_IsLayerPhysicalStateCurrent = True

End Function


' Combine le contrôle de l'image avec celui des tâches ; en vue de synthèse, utilise le contrôle propre à cette projection.
Public Function GanttDependencySvg_IsPhysicalStateCurrent(ByVal ws As Worksheet) As Boolean

    If GetGanttViewMode() = "SUMMARY" Then
        If Not GanttViewState_IsSummaryProjectionCurrent(ws) Then Exit Function
        GanttDependencySvg_IsPhysicalStateCurrent = _
            GanttDependencySvg_IsLayerPhysicalStateCurrent(ws)
        Exit Function
    End If
    If Not GanttDependencySvg_IsTaskGeometryCurrent(ws) Then Exit Function
    GanttDependencySvg_IsPhysicalStateCurrent = _
        GanttDependencySvg_IsLayerPhysicalStateCurrent(ws)

End Function


' Associe les changements de formes déjà connues aux identifiants de tâches pour cibler une reprise locale. Renvoie Nothing si la comparaison de géométrie est impossible.
Public Function GanttDependencySvg_GetPhysicallyDirtyTaskIds( _
    ByVal ws As Worksheet, _
    ByVal rowById As Object) As Object

    Dim dirtyIds As Object
    Dim currentByShape As Object
    Dim idKey As Variant
    Dim taskId As String
    Dim ganttRow As Long
    Dim dataRow As Long
    Dim shapePrefix As Variant
    Dim shapeName As String

    Set dirtyIds = CreateObject("Scripting.Dictionary")
    If ws Is Nothing Then
        Set GanttDependencySvg_GetPhysicallyDirtyTaskIds = dirtyIds
        Exit Function
    End If
    If rowById Is Nothing Then
        Set GanttDependencySvg_GetPhysicallyDirtyTaskIds = dirtyIds
        Exit Function
    End If
    If gLastTaskGeometryByShape Is Nothing Then
        Set GanttDependencySvg_GetPhysicallyDirtyTaskIds = Nothing
        Exit Function
    End If

    Set currentByShape = GanttDependencySvg_BuildTaskGeometryMap(ws)
    If currentByShape Is Nothing Then
        Set GanttDependencySvg_GetPhysicallyDirtyTaskIds = Nothing
        Exit Function
    End If

    For Each idKey In rowById.Keys
        taskId = CStr(idKey)
        ganttRow = CLng(rowById(taskId))
        dataRow = ganttRow - 5 + 1
        If dataRow > 0 Then
            For Each shapePrefix In Array("TASK_", "MS_", "SUM_")
                shapeName = CStr(shapePrefix) & CStr(dataRow)
                If GanttDependencySvg_ShapeGeometryChanged(shapeName, currentByShape) Then
                    dirtyIds(taskId) = True
                    Exit For
                End If
                shapeName = CStr(shapePrefix) & taskId
                If GanttDependencySvg_ShapeGeometryChanged(shapeName, currentByShape) Then
                    dirtyIds(taskId) = True
                    Exit For
                End If
            Next shapePrefix
        End If
    Next idKey

    Profiler_RecordOperation "GanttPhysicalDirtyIds", dirtyIds.Count, 0#
    Set GanttDependencySvg_GetPhysicallyDirtyTaskIds = dirtyIds

End Function


' Vérifie que chaque tracé contient au moins un segment marqué avec une flèche ; ne contrôle pas sa position terminale effective.
Public Function GanttDependencySvg_AllRoutesHaveTerminalArrow() As Boolean

    Dim routeId As Variant
    Dim route As clsGanttDependencyRoute
    Dim segment As Object
    Dim hasArrow As Boolean

    If gRoutesById Is Nothing Then Exit Function
    If gRoutesById.Count = 0 Then Exit Function

    For Each routeId In gRoutesById.Keys
        Set route = gRoutesById(CStr(routeId))
        hasArrow = False
        For Each segment In route.Segments
            If SvgParseBoolean(segment("Arrow")) Then
                hasArrow = True
                Exit For
            End If
        Next segment
        If Not hasArrow Then Exit Function
    Next routeId

    GanttDependencySvg_AllRoutesHaveTerminalArrow = True

End Function


' Expose les modes de rendu, volumes de tracés, invalidations et compteurs de publication pour le diagnostic de session.
Public Function GanttDependencySvg_GetDiagnostics() As Variant

    Dim result(1 To 1, 1 To 10) As Variant
    Dim dirtyCount As Long

    EnsureModeInitialized
    If Not gDirtyLinkIds Is Nothing Then dirtyCount = gDirtyLinkIds.Count
    result(1, 1) = gRequestedMode
    result(1, 2) = gActiveMode
    result(1, 3) = GanttDependencySvg_RouteCount()
    result(1, 4) = GanttDependencySvg_SegmentCount()
    result(1, 5) = dirtyCount
    result(1, 6) = gFullModelDirty
    result(1, 7) = gGenerationCount
    result(1, 8) = gInsertionCount
    result(1, 9) = gFallbackCount
    result(1, 10) = gLastFallbackReason
    GanttDependencySvg_GetDiagnostics = result

End Function


' Rassemble les états du cache, de l'image, des tracés et de la géométrie ; en mode historique, contrôle les segments Excel plutôt que l'image.
Public Function GanttDependencySvg_GetPersistentCacheDiagnostics(ByVal ws As Worksheet) As Variant

    Dim result(1 To 1, 1 To 13) As Variant
    Dim cacheWs As Worksheet
    Dim layer As Shape
    Dim layerSignature As String

    EnsureModeInitialized
    Set cacheWs = GetSvgCacheSheet(False)
    Set layer = GetLayerShape(ws)
    If Not layer Is Nothing Then layerSignature = GetLayerCacheSignature(layer)

    result(1, 1) = Not cacheWs Is Nothing
    result(1, 2) = Not layer Is Nothing
    result(1, 3) = Len(layerSignature) > 0
    result(1, 4) = GanttDependencySvg_HasRoutes()
    result(1, 5) = GanttDependencySvg_RouteCount()
    result(1, 6) = GanttDependencySvg_SegmentCount()
    result(1, 7) = gFullModelDirty
    result(1, 8) = gLastContentHash
    result(1, 9) = gLastFallbackReason
    result(1, 10) = GanttDependencySvg_IsTaskGeometryCurrent(ws)
    result(1, 11) = GanttDependencySvg_AllRoutesHaveTerminalArrow()
    result(1, 12) = GanttDependencySvg_IsLayerPhysicalStateCurrent(ws)
    If gActiveMode = HISTORICAL_MODE And Not IsAggregatedScaleMode() Then
        result(1, 12) = GanttDependency_HistoricalRoutesAreCurrent(ws, gRoutesById)
    End If
    result(1, 13) = Not gRoutesById Is Nothing
    GanttDependencySvg_GetPersistentCacheDiagnostics = result

End Function


' Écrit les coordonnées et attributs des segments dans un fichier tabulé pour permettre leur examen hors du Gantt.
Public Function GanttDependencySvg_ExportRoutes(ByVal outputPath As String) As Boolean

    Dim fso As Object
    Dim stream As Object
    Dim routeKeys As Variant
    Dim routeKey As Variant
    Dim route As clsGanttDependencyRoute
    Dim segment As Object
    Dim i As Long

    On Error GoTo Failed
    If gRoutesById Is Nothing Then Exit Function

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set stream = fso.CreateTextFile(outputPath, True, False)
    stream.WriteLine "LinkID" & vbTab & "PredID" & vbTab & "SuccID" & vbTab & _
        "LinkType" & vbTab & "Lag" & vbTab & "SegmentIndex" & vbTab & _
        "X1" & vbTab & "Y1" & vbTab & "X2" & vbTab & "Y2" & vbTab & "Arrow"

    routeKeys = SortedDictionaryKeys(gRoutesById)
    For Each routeKey In routeKeys
        Set route = gRoutesById(CStr(routeKey))
        For i = 1 To route.Segments.Count
            Set segment = route.Segments(i)
            stream.WriteLine _
                route.LinkId & vbTab & route.PredId & vbTab & route.SuccId & vbTab & _
                route.LinkType & vbTab & SvgNumber(route.Lag) & vbTab & CStr(i) & vbTab & _
                SvgNumber(CDbl(segment("X1"))) & vbTab & SvgNumber(CDbl(segment("Y1"))) & vbTab & _
                SvgNumber(CDbl(segment("X2"))) & vbTab & SvgNumber(CDbl(segment("Y2"))) & vbTab & _
                SvgBoolToken(CBool(segment("Arrow")))
        Next i
    Next routeKey

    stream.Close
    GanttDependencySvg_ExportRoutes = True
    Exit Function

Failed:
    On Error Resume Next
    If Not stream Is Nothing Then stream.Close
    On Error GoTo 0

End Function


' Exporte un document SVG reconstruit depuis les tracés en mémoire, sans extraire ni modifier l'image Excel.
Public Function GanttDependencySvg_ExportCurrentSvg(ByVal outputPath As String) As Boolean

    Dim svgText As String
    Dim minX As Double
    Dim minY As Double
    Dim maxX As Double
    Dim maxY As Double
    Dim fso As Object
    Dim stream As Object

    On Error GoTo Failed
    If gRoutesById Is Nothing Then Exit Function
    svgText = BuildSvgDocument(minX, minY, maxX, maxY)
    If Len(svgText) = 0 Then Exit Function

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set stream = fso.CreateTextFile(outputPath, True, False)
    stream.Write svgText
    stream.Close
    GanttDependencySvg_ExportCurrentSvg = True
    Exit Function

Failed:
    On Error Resume Next
    If Not stream Is Nothing Then stream.Close
    On Error GoTo 0

End Function


' Assemble les tracés visibles et leurs flèches dans un document SVG, en calculant une emprise commune avec marge.
Private Function BuildSvgDocument( _
    ByRef minX As Double, _
    ByRef minY As Double, _
    ByRef maxX As Double, _
    ByRef maxY As Double) As String

    Dim perfScope As clsPerfScope
    Dim routeKeys As Variant
    Dim routeKey As Variant
    Dim route As clsGanttDependencyRoute
    Dim segment As Object
    Dim body As String
    Dim arrowBody As String
    Dim routePath As String
    Dim i As Long
    Dim firstBounds As Boolean
    Dim routesSerialized As Long
    Dim segmentsSerialized As Long
    Dim x1 As Double
    Dim y1 As Double
    Dim x2 As Double
    Dim y2 As Double

    Set perfScope = Profiler_BeginScope("GanttDependencySvg_BuildDocument", "Dependency SVG")
    firstBounds = True
    routeKeys = SortedDictionaryKeys(gRoutesById)

    For Each routeKey In routeKeys
        Set route = gRoutesById(CStr(routeKey))
        If route.Visible And route.SegmentCount > 0 Then
            If firstBounds Then
                minX = route.MinX
                minY = route.MinY
                maxX = route.MaxX
                maxY = route.MaxY
                firstBounds = False
            Else
                If route.MinX < minX Then minX = route.MinX
                If route.MinY < minY Then minY = route.MinY
                If route.MaxX > maxX Then maxX = route.MaxX
                If route.MaxY > maxY Then maxY = route.MaxY
            End If
        End If
    Next routeKey

    If firstBounds Then Exit Function
    minX = minX - SVG_MARGIN
    minY = minY - SVG_MARGIN
    maxX = maxX + SVG_MARGIN
    maxY = maxY + SVG_MARGIN

    For Each routeKey In routeKeys
        Set route = gRoutesById(CStr(routeKey))
        If route.Visible And route.SegmentCount > 0 Then
            routesSerialized = routesSerialized + 1
            routePath = ""
            For i = 1 To route.Segments.Count
                Set segment = route.Segments(i)
                segmentsSerialized = segmentsSerialized + 1
                x1 = CDbl(segment("X1")) - minX
                y1 = CDbl(segment("Y1")) - minY
                x2 = CDbl(segment("X2")) - minX
                y2 = CDbl(segment("Y2")) - minY

                routePath = routePath & "M " & SvgNumber(x1) & " " & SvgNumber(y1) & _
                    " L " & SvgNumber(x2) & " " & SvgNumber(y2) & " "
                If CBool(segment("Arrow")) Then
                    arrowBody = arrowBody & BuildArrowPolygon(x1, y1, x2, y2)
                End If
            Next i

            body = body & "<path id=""" & XmlEscape(CStr(routeKey)) & """ d=""" & _
                Trim$(routePath) & """/>" & vbCrLf
        End If
    Next routeKey

    BuildSvgDocument = _
        "<?xml version=""1.0"" encoding=""UTF-8""?>" & vbCrLf & _
        "<svg xmlns=""http://www.w3.org/2000/svg"" viewBox=""0 0 " & _
        SvgNumber(maxX - minX) & " " & SvgNumber(maxY - minY) & _
        """ width=""" & SvgNumber(maxX - minX) & "pt"" height=""" & _
        SvgNumber(maxY - minY) & "pt"">" & vbCrLf & _
        "<g fill=""none"" stroke=""" & SVG_LINE_COLOR & """ stroke-width=""" & _
        SvgNumber(SVG_LINE_WEIGHT) & """ stroke-linecap=""butt"" stroke-linejoin=""miter"">" & vbCrLf & _
        body & "</g>" & vbCrLf & _
        "<g fill=""" & SVG_LINE_COLOR & """ stroke=""none"">" & vbCrLf & _
        arrowBody & "</g>" & vbCrLf & "</svg>"

    Profiler_RecordOperation "DependencySvgRoutesSerialized", routesSerialized, 0#
    Profiler_RecordOperation "DependencySvgSegmentsSerialized", segmentsSerialized, 0#

End Function


' Construit la pointe triangulaire orientée selon le dernier segment ; ignore une direction trop courte pour être exploitable.
Private Function BuildArrowPolygon( _
    ByVal x1 As Double, _
    ByVal y1 As Double, _
    ByVal x2 As Double, _
    ByVal y2 As Double) As String

    Dim dx As Double
    Dim dy As Double
    Dim lengthValue As Double
    Dim ux As Double
    Dim uy As Double
    Dim baseX As Double
    Dim baseY As Double
    Dim perpX As Double
    Dim perpY As Double

    dx = x2 - x1
    dy = y2 - y1
    lengthValue = Sqr((dx * dx) + (dy * dy))
    If lengthValue < 0.1 Then Exit Function

    ux = dx / lengthValue
    uy = dy / lengthValue
    baseX = x2 - (ux * SVG_ARROW_LENGTH)
    baseY = y2 - (uy * SVG_ARROW_LENGTH)
    perpX = -uy * SVG_ARROW_HALF_WIDTH
    perpY = ux * SVG_ARROW_HALF_WIDTH

    BuildArrowPolygon = "<polygon points=""" & _
        SvgNumber(x2) & "," & SvgNumber(y2) & " " & _
        SvgNumber(baseX + perpX) & "," & SvgNumber(baseY + perpY) & " " & _
        SvgNumber(baseX - perpX) & "," & SvgNumber(baseY - perpY) & """/>" & vbCrLf

End Function


' Écrit le document dans un fichier temporaire afin qu'Excel puisse l'insérer comme image.
Private Function WriteSvgTempFile(ByVal svgText As String) As String

    Dim perfScope As clsPerfScope
    Dim fso As Object
    Dim folderPath As String
    Dim filePath As String
    Dim stream As Object

    Set perfScope = Profiler_BeginScope("GanttDependencySvg_WriteFile", "Dependency SVG")
    folderPath = Environ$("TEMP") & "\ProjectEngineSvg"
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then fso.CreateFolder folderPath

    filePath = folderPath & "\dependencies_" & Format$(Now, "yyyymmdd_hhnnss") & _
        "_" & CStr(gGenerationCount + 1) & ".svg"
    Set stream = fso.CreateTextFile(filePath, True, False)
    stream.Write svgText
    stream.Close
    WriteSvgTempFile = filePath

End Function


' Supprime le fichier SVG temporaire indiqué lorsqu'il existe, après son utilisation pour l'insertion.
Private Sub DeleteTempFile(ByVal filePath As String)

    Dim fso As Object
    Dim errorNumber As Long, errorSource As String, errorDescription As String
    Dim stillExists As Boolean, verificationError As Long

    If Len(filePath) = 0 Then Exit Sub
    On Error GoTo Failed
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists(filePath) Then fso.DeleteFile filePath, True
    Exit Sub

Failed:
    errorNumber = Err.Number
    errorSource = Err.Source
    errorDescription = Err.Description
    If errorNumber = 53 Or errorNumber = 76 Then
        ' Another process may have removed the file after FileExists succeeded.
        On Error Resume Next
        Err.Clear
        stillExists = fso.FileExists(filePath)
        verificationError = Err.Number
        Err.Clear
        On Error GoTo 0
        If verificationError = 0 And Not stillExists Then Exit Sub
    End If
    Err.Raise errorNumber, errorSource, errorDescription

End Sub


' Supprime les formes DEP_ devenues redondantes après publication de l'image SVG.
Private Sub DeleteHistoricalSegments(ByVal ws As Worksheet)

    Dim i As Long
    Dim deletedCount As Long
    Dim shapeName As String

    For i = ws.Shapes.Count To 1 Step -1
        shapeName = CStr(ws.Shapes(i).Name)
        If Left$(shapeName, 4) = "DEP_" Then
            ws.Shapes(i).Delete
            deletedCount = deletedCount + 1
        End If
    Next i

    Profiler_RecordOperation "GanttDependencySvgHistoricalSegmentsDeleted", deletedCount, 0#

End Sub


' Écrit en bloc les métadonnées et tous les segments dans la feuille de cache très masquée ; un échec est comptabilisé sans être propagé.
Private Sub SavePersistentRouteCache( _
    ByVal ws As Worksheet, _
    ByVal contentHash As String, _
    ByVal cacheSignature As String)

    Dim cacheWs As Worksheet
    Dim routeKeys As Variant
    Dim routeKey As Variant
    Dim route As clsGanttDependencyRoute
    Dim segment As Object
    Dim arr As Variant
    Dim rowIndex As Long
    Dim i As Long
    Dim segmentCount As Long

    On Error GoTo Failed
    If gRoutesById Is Nothing Then Exit Sub
    If gRoutesById.Count = 0 Then Exit Sub
    If Len(cacheSignature) = 0 Then Exit Sub
    If Not IsArray(gLayerCanvas) Then Exit Sub

    segmentCount = GanttDependencySvg_SegmentCount()
    If segmentCount = 0 Then Exit Sub

    Set cacheWs = GetSvgCacheSheet(True)
    If cacheWs Is Nothing Then Exit Sub

    ReDim arr(1 To segmentCount + 2, 1 To 13)
    arr(1, 1) = "RecordType"
    arr(1, 2) = "CacheVersion"
    arr(1, 3) = "SignatureOrLinkID"
    arr(1, 4) = "ContentHashOrPredID"
    arr(1, 5) = "GeneratedAtOrSuccID"
    arr(1, 6) = "ScaleOrLinkType"
    arr(1, 7) = "RouteCountOrLag"
    arr(1, 8) = "SegmentIndex"
    arr(1, 9) = "X1"
    arr(1, 10) = "Y1"
    arr(1, 11) = "X2"
    arr(1, 12) = "Y2"
    arr(1, 13) = "Arrow"

    arr(2, 1) = "META"
    arr(2, 2) = SVG_CACHE_VERSION
    arr(2, 3) = cacheSignature
    arr(2, 4) = contentHash
    arr(2, 5) = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    arr(2, 6) = GetGanttTimelineScaleMode()
    arr(2, 7) = gRoutesById.Count
    arr(2, 8) = segmentCount
    arr(2, 9) = gLastTaskGeometrySignature
    arr(2, 10) = gLayerCanvas(0)
    arr(2, 11) = gLayerCanvas(1)
    arr(2, 12) = gLayerCanvas(2)
    arr(2, 13) = gLayerCanvas(3)

    rowIndex = 3
    routeKeys = SortedDictionaryKeys(gRoutesById)
    For Each routeKey In routeKeys
        Set route = gRoutesById(CStr(routeKey))
        For i = 1 To route.Segments.Count
            Set segment = route.Segments(i)
            arr(rowIndex, 1) = "ROUTE"
            arr(rowIndex, 2) = SVG_CACHE_VERSION
            arr(rowIndex, 3) = route.LinkId
            arr(rowIndex, 4) = route.PredId
            arr(rowIndex, 5) = route.SuccId
            arr(rowIndex, 6) = route.LinkType
            arr(rowIndex, 7) = SvgNumber(route.Lag)
            arr(rowIndex, 8) = i
            arr(rowIndex, 9) = SvgNumber(CDbl(segment("X1")))
            arr(rowIndex, 10) = SvgNumber(CDbl(segment("Y1")))
            arr(rowIndex, 11) = SvgNumber(CDbl(segment("X2")))
            arr(rowIndex, 12) = SvgNumber(CDbl(segment("Y2")))
            arr(rowIndex, 13) = SvgBoolToken(CBool(segment("Arrow")))
            rowIndex = rowIndex + 1
        Next i
    Next routeKey

    cacheWs.Cells.Clear
    cacheWs.Range("A1").Resize(UBound(arr, 1), UBound(arr, 2)).Value = arr
    cacheWs.Visible = xlSheetVeryHidden

    Profiler_RecordOperation "GanttDependencySvgCacheSaved", gRoutesById.Count, 0#
    Profiler_RecordOperation "GanttDependencySvgCacheSavedSegments", segmentCount, 0#
    Profiler_RecordOperation "DependencySvgRoutesPersisted", gRoutesById.Count, 0#
    Profiler_RecordOperation "DependencySvgSegmentsPersisted", segmentCount, 0#
    Exit Sub

Failed:
    Profiler_RecordOperation "GanttDependencySvgCacheSaveFailed", 1, 0#

End Sub


' Signe un ensemble de tracés dans un ordre stable en intégrant version, échelle, contenu SVG et coordonnées des segments.
Private Function BuildRouteSnapshotSignature(ByVal contentHash As String, Optional ByVal routes As Object = Nothing, Optional ByVal canvas As Variant) As String

    Dim routeKeys As Variant
    Dim routeKey As Variant
    Dim route As clsGanttDependencyRoute
    Dim segment As Object
    Dim i As Long
    Dim segmentCount As Long
    Dim textValue As String

    If routes Is Nothing Then Set routes = gRoutesById
    If routes Is Nothing Then Exit Function

    textValue = SVG_CACHE_VERSION & "|" & GetGanttTimelineScaleMode() & "|" & _
        CStr(routes.Count) & "|" & contentHash
    If IsMissing(canvas) Then canvas = gLayerCanvas
    If IsArray(canvas) Then
        textValue = textValue & "|CANVAS_V1|" & SvgNumber(canvas(0)) & "|" & SvgNumber(canvas(1)) & _
            "|" & SvgNumber(canvas(2)) & "|" & SvgNumber(canvas(3))
    End If

    routeKeys = SortedDictionaryKeys(routes)
    For Each routeKey In routeKeys
        Set route = routes(CStr(routeKey))
        textValue = textValue & "|" & route.LinkId & "," & route.PredId & "," & _
            route.SuccId & "," & route.LinkType & "," & SvgNumber(route.Lag)
        For i = 1 To route.Segments.Count
            Set segment = route.Segments(i)
            textValue = textValue & "," & CStr(i) & ":" & _
                SvgNumber(CDbl(segment("X1"))) & "," & _
                SvgNumber(CDbl(segment("Y1"))) & "," & _
                SvgNumber(CDbl(segment("X2"))) & "," & _
                SvgNumber(CDbl(segment("Y2"))) & "," & _
                SvgBoolToken(CBool(segment("Arrow")))
            segmentCount = segmentCount + 1
        Next i
    Next routeKey

    BuildRouteSnapshotSignature = SVG_CACHE_VERSION & "|" & CStr(segmentCount) & "|" & StableTextHash(textValue)

End Function


' Attache la signature du cache à l'image dans ses balises et son texte alternatif pour permettre la reprise après réouverture.
Private Sub ApplyLayerCacheSignature(ByVal shp As Shape, ByVal cacheSignature As String)

    If shp Is Nothing Then Exit Sub
    If Len(cacheSignature) = 0 Then Exit Sub

    On Error Resume Next
    shp.AlternativeText = SVG_CACHE_ALT_PREFIX & cacheSignature
    shp.Tags.Delete SVG_CACHE_TAG_SIGNATURE
    shp.Tags.Add SVG_CACHE_TAG_SIGNATURE, cacheSignature
    On Error GoTo 0

End Sub


' Compare le cadre publié et le cadre observé sans changer la tolérance physique.
Private Function CanvasBoundsMatch(ByVal observed As Variant, ByVal expected As Variant) As Boolean
    Dim i As Long
    For i = 0 To 3
        If Abs(CDbl(observed(i)) - CDbl(expected(i))) > SVG_PHYSICAL_TOLERANCE Then Exit Function
    Next i
    CanvasBoundsMatch = True
End Function

' Adapte seulement le viewport ; les coordonnées absolues des routes restent inchangées.
Private Function BuildCalibratedSvgDocument(ByVal source As String, ByVal originX As Double, ByVal originY As Double, ByVal canvas As Variant) As String
    Dim document As Object
    If canvas(2) <= 0 Or canvas(3) <= 0 Then Err.Raise 5, , "SvgCanvasInvalid"
    Set document = CreateObject("MSXML2.DOMDocument.6.0")
    document.async = False
    document.resolveExternals = False
    If Not document.LoadXML(source) Then Err.Raise 5, , "SvgCanvasDocumentInvalid"
    With document.documentElement
        .setAttribute "viewBox", SvgNumber(canvas(0) - originX) & " " & SvgNumber(canvas(1) - originY) & _
            " " & SvgNumber(canvas(2)) & " " & SvgNumber(canvas(3))
        .setAttribute "width", SvgNumber(canvas(2)) & "pt"
        .setAttribute "height", SvgNumber(canvas(3)) & "pt"
        .setAttribute "preserveAspectRatio", "none"
    End With
    BuildCalibratedSvgDocument = document.XML
End Function

' Rétablit les dimensions, la position, la visibilité et le placement libre attendus d'une image réutilisée, sans réécrire les coordonnées déjà conformes.
Private Sub ApplyLayerPhysicalState( _
    ByVal shp As Shape, _
    ByVal layerLeft As Double, _
    ByVal layerTop As Double, _
    ByVal layerWidth As Double, _
    ByVal layerHeight As Double)

    If shp Is Nothing Then Exit Sub
    If layerWidth < 1# Then layerWidth = 1#
    If layerHeight < 1# Then layerHeight = 1#

    shp.LockAspectRatio = msoFalse
    shp.Placement = xlFreeFloating
    If Abs(CDbl(shp.Left) - layerLeft) > SVG_PHYSICAL_TOLERANCE Then shp.Left = layerLeft
    If Abs(CDbl(shp.Top) - layerTop) > SVG_PHYSICAL_TOLERANCE Then shp.Top = layerTop
    If Abs(CDbl(shp.Width) - layerWidth) > SVG_PHYSICAL_TOLERANCE Then shp.Width = layerWidth
    If Abs(CDbl(shp.Height) - layerHeight) > SVG_PHYSICAL_TOLERANCE Then shp.Height = layerHeight
    If shp.Visible <> msoTrue Then shp.Visible = msoTrue

End Sub


' Déduit l'emprise de l'image des tracés visibles avec la même marge que le document SVG.
Private Function GanttDependencySvg_TryGetExpectedLayerBounds( _
    ByRef layerLeft As Double, _
    ByRef layerTop As Double, _
    ByRef layerWidth As Double, _
    ByRef layerHeight As Double) As Boolean

    Dim routeKey As Variant
    Dim route As clsGanttDependencyRoute
    Dim firstBounds As Boolean
    Dim maxX As Double
    Dim maxY As Double

    If IsArray(gLayerCanvas) Then
        layerLeft = gLayerCanvas(0): layerTop = gLayerCanvas(1)
        layerWidth = gLayerCanvas(2): layerHeight = gLayerCanvas(3)
        GanttDependencySvg_TryGetExpectedLayerBounds = True
        Exit Function
    End If

    If gRoutesById Is Nothing Then Exit Function
    If gRoutesById.Count = 0 Then Exit Function

    firstBounds = True
    For Each routeKey In gRoutesById.Keys
        Set route = gRoutesById(CStr(routeKey))
        If route.Visible And route.SegmentCount > 0 Then
            If firstBounds Then
                layerLeft = route.MinX
                layerTop = route.MinY
                maxX = route.MaxX
                maxY = route.MaxY
                firstBounds = False
            Else
                If route.MinX < layerLeft Then layerLeft = route.MinX
                If route.MinY < layerTop Then layerTop = route.MinY
                If route.MaxX > maxX Then maxX = route.MaxX
                If route.MaxY > maxY Then maxY = route.MaxY
            End If
        End If
    Next routeKey
    If firstBounds Then Exit Function

    layerLeft = layerLeft - SVG_MARGIN
    layerTop = layerTop - SVG_MARGIN
    maxX = maxX + SVG_MARGIN
    maxY = maxY + SVG_MARGIN
    layerWidth = maxX - layerLeft
    layerHeight = maxY - layerTop
    If layerWidth < 1# Then layerWidth = 1#
    If layerHeight < 1# Then layerHeight = 1#
    GanttDependencySvg_TryGetExpectedLayerBounds = True

End Function


' Lit la signature portée par l'image, en utilisant le texte alternatif lorsque la balise dédiée est absente.
Private Function GetLayerCacheSignature(ByVal shp As Shape) As String

    Dim rawValue As String

    If shp Is Nothing Then Exit Function

    On Error Resume Next
    rawValue = CStr(shp.Tags(SVG_CACHE_TAG_SIGNATURE))
    On Error GoTo 0
    If Len(rawValue) > 0 Then
        GetLayerCacheSignature = rawValue
        Exit Function
    End If

    rawValue = CStr(shp.AlternativeText)
    If Left$(rawValue, Len(SVG_CACHE_ALT_PREFIX)) = SVG_CACHE_ALT_PREFIX Then
        GetLayerCacheSignature = Mid$(rawValue, Len(SVG_CACHE_ALT_PREFIX) + 1)
    End If

End Function


' Retrouve la feuille de cache du classeur et, sur demande explicite, la crée en visibilité très masquée.
Private Function GetSvgCacheSheet(ByVal createIfMissing As Boolean) As Worksheet

    On Error Resume Next
    Set GetSvgCacheSheet = ThisWorkbook.Worksheets(SVG_CACHE_SHEET_NAME)
    On Error GoTo 0

    If GetSvgCacheSheet Is Nothing And createIfMissing Then
        Set GetSvgCacheSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        GetSvgCacheSheet.Name = SVG_CACHE_SHEET_NAME
        GetSvgCacheSheet.Visible = xlSheetVeryHidden
    End If

End Function


' Recherche uniquement la forme nommée comme image SVG définitive et laisse le résultat vide si elle manque.
Private Function GetLayerShape(ByVal ws As Worksheet) As Shape

    On Error Resume Next
    Set GetLayerShape = ws.Shapes(SVG_LAYER_NAME)
    On Error GoTo 0

End Function


' Condense un texte en empreinte numérique reproductible pour comparer les contenus et géométries ; ce n'est pas une signature de sécurité.
Private Function StableTextHash(ByVal textValue As String) As String

    Dim hashValue As Double
    Dim i As Long

    hashValue = 5381#
    For i = 1 To Len(textValue)
        hashValue = (hashValue * 33#) + AscW(Mid$(textValue, i, 1))
        hashValue = hashValue - (Fix(hashValue / 2147483647#) * 2147483647#)
    Next i
    StableTextHash = CStr(CLng(hashValue))

End Function


' Relit les coordonnées du cache selon qu'Excel les a conservées en texte à point décimal ou en valeurs numériques, sans conversion dépendante de la langue.
Private Function SvgCacheNumber(ByVal value As Variant) As Double
    ' Excel can persist the canonical numeric strings as numeric cells.
    ' Do not round-trip a Double through locale-dependent CStr and invariant Val.
    If VarType(value) = vbString Then
        SvgCacheNumber = Val(CStr(value))
    Else
        SvgCacheNumber = CDbl(value)
    End If
End Function


' Formate les coordonnées avec un point décimal et au plus trois décimales pour produire un SVG stable entre paramètres régionaux.
Private Function SvgNumber(ByVal value As Double) As String

    SvgNumber = Replace$(Format$(value, "0.###"), ",", ".")
    If Right$(SvgNumber, 1) = "." Then SvgNumber = Left$(SvgNumber, Len(SvgNumber) - 1)
    If SvgNumber = "-0" Then SvgNumber = "0"

End Function


' Sérialise un booléen sous une forme textuelle stable pour les signatures et exports du cache.
Private Function SvgBoolToken(ByVal value As Boolean) As String

    If value Then
        SvgBoolToken = "TRUE"
    Else
        SvgBoolToken = "FALSE"
    End If

End Function


' Reconnaît les valeurs vraies textuelles ou numériques admises dans les données de cache, y compris leurs variantes françaises.
Private Function SvgParseBoolean(ByVal value As Variant) As Boolean

    Dim rawValue As String

    rawValue = UCase$(Trim$(CStr(value)))
    Select Case rawValue
        Case "TRUE", "VRAI", "YES", "OUI", "1", "-1", "Y", "T"
            SvgParseBoolean = True
    End Select

End Function


' Sélectionne les formes de tâches, de jalons et de synthèses à inclure dans le contrôle de géométrie.
Private Function IsTaskGeometrySignatureShape(ByVal shapeName As String) As Boolean

    IsTaskGeometrySignatureShape = _
        (Left$(shapeName, 5) = "TASK_") Or _
        (Left$(shapeName, 3) = "MS_") Or _
        (Left$(shapeName, 4) = "SUM_")

End Function


' Protège les caractères réservés avant d'insérer un identifiant de lien dans un attribut XML.
Private Function XmlEscape(ByVal value As String) As String

    value = Replace$(value, "&", "&amp;")
    value = Replace$(value, """", "&quot;")
    value = Replace$(value, "<", "&lt;")
    value = Replace$(value, ">", "&gt;")
    XmlEscape = value

End Function


' Fournit les clés du registre dans un ordre déterministe pour stabiliser les exports et signatures.
Private Function SortedDictionaryKeys(ByVal source As Object) As Variant

    Dim values As Variant

    values = source.Keys
    If source.Count > 1 Then QuickSortStrings values, LBound(values), UBound(values)
    SortedDictionaryKeys = values

End Function


' Trie les identifiants selon leur valeur binaire afin que l'ordre d'insertion du dictionnaire n'influence pas les signatures.
Private Sub QuickSortStrings(ByRef values As Variant, ByVal first As Long, ByVal last As Long)

    Dim low As Long
    Dim high As Long
    Dim pivot As String
    Dim temp As Variant

    low = first
    high = last
    pivot = CStr(values((first + last) \ 2))

    Do While low <= high
        Do While StrComp(CStr(values(low)), pivot, vbBinaryCompare) < 0
            low = low + 1
        Loop
        Do While StrComp(CStr(values(high)), pivot, vbBinaryCompare) > 0
            high = high - 1
        Loop
        If low <= high Then
            temp = values(low)
            values(low) = values(high)
            values(high) = temp
            low = low + 1
            high = high - 1
        End If
    Loop

    If first < high Then QuickSortStrings values, first, high
    If low < last Then QuickSortStrings values, low, last

End Sub
