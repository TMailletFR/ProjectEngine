Attribute VB_Name = "mod_CalcCoreProdWrapper"
Option Explicit

' Nom et mission : mod_CalcCoreProdWrapper prépare les données Excel nécessaires à l'appel du moteur Core.
' Responsabilité : alimenter la parenté et les indicateurs de synthèse de CALC et développer les liens de synthèses vers leurs tâches feuilles en conservant leur origine.
' Entrées : tables WBS et CALC, réseau canonique des liens et correspondances de colonnes.
' Sorties : colonnes ParentID et IsSummary, liens par successeur utilisables en mémoire et, pour l'entrée pilote explicite, sorties Core écrites dans CALC.
' Interactions : le lecteur canonique fournit les liens ; les outils de hiérarchie du Core fournissent les enfants ; Run_Calc_Core et WriteCoreOutputsToCalc exécutent puis écrivent le calcul pilote.
' Limites : le pilote n'est pas le workflow complet de mise à jour du planning ; les helpers de préparation sont réutilisables, sans acquérir pour autant le rendu ou la publication WBS.


' Entrée pilote explicite : prépare la hiérarchie CALC et les liens développés, exécute le Core en mémoire puis écrit ses sorties dans CALC. Ne réalise pas à elle seule la synchronisation et la projection d'un Update complet.
Public Sub Run_Calc_Core_PROD_Pilot()

    Dim wsCalc As Worksheet
    Dim wsWBS As Worksheet
    Dim tblCalc As ListObject
    Dim tblWBS As ListObject

    Dim mapCalc As Object
    Dim dataArr As Variant
    Dim linksBySuccId As Object

    On Error GoTo ErrHandler

    Set wsCalc = ThisWorkbook.Worksheets("CALC")
    Set wsWBS = ThisWorkbook.Worksheets("WBS")
    Set tblCalc = wsCalc.ListObjects("tbl_CALC")
    Set tblWBS = wsWBS.ListObjects("tbl_WBS")

    If tblCalc.DataBodyRange Is Nothing Then

        CalcCoreProd_ShowConsoleMessage _
            "WARNING", _
            "DIAG.CORE_PILOT.CALC_EMPTY"

        Exit Sub

    End If

    If tblWBS.DataBodyRange Is Nothing Then

        CalcCoreProd_ShowConsoleMessage _
            "WARNING", _
            "DIAG.CORE_PILOT.WBS_EMPTY"

        Exit Sub

    End If

    BeginMacroRun "Run_Calc_Core_PROD_Pilot"

    Ensure_Calc_Infrastructure
    FillCalcParentAndSummaryFromWBS tblCalc, tblWBS

    Set mapCalc = CanonicalIdentity_BuildColumnMap(tblCalc)
    dataArr = tblCalc.DataBodyRange.value

    Set linksBySuccId = BuildCoreLinksBySucc_FromLogicLinksTable_Expanded(tblCalc)

    Run_Calc_Core dataArr, mapCalc, linksBySuccId

    WriteCoreOutputsToCalc tblCalc, mapCalc, dataArr

    CalcCoreProd_ShowConsoleMessage _
        "INFO", _
        "DIAG.CORE_PILOT.COMPLETE"

SafeExit:
    EndMacroRun
    Exit Sub

ErrHandler:

    CalcCoreProd_ShowConsoleMessage _
        "STOP", _
        "DIAG.CORE_PILOT.ERROR", _
        TextCatalog_Arguments("Details", Err.Description)

    Resume SafeExit

End Sub

' Déduit les parents et les synthèses depuis les WBS normalisées, les rapproche des ID CALC et écrit les deux colonnes en bloc.
Public Sub FillCalcParentAndSummaryFromWBS( _
    ByVal tblCalc As ListObject, _
    ByVal tblWBS As ListObject)

    Dim perfScope As clsPerfScope

    Dim mapCalc As Object
    Dim mapWBS As Object

    Dim arrCalc As Variant
    Dim arrWBS As Variant

    Dim rowByCalcId As Object
    Dim idByWBS As Object
    Dim parentIdById As Object
    Dim childCountByParent As Object

    Dim r As Long
    Dim idVal As String
    Dim wbsVal As String
    Dim parentWbs As String
    Dim parentId As String

    Set perfScope = Profiler_BeginScope("FillCalcParentAndSummaryFromWBS", "Excel Table Write")

    Set mapCalc = CanonicalIdentity_BuildColumnMap(tblCalc)
    Set mapWBS = CanonicalIdentity_BuildColumnMap(tblWBS)

    RequireColumn mapCalc, "ID", "tbl_CALC"
    RequireColumn mapCalc, "ParentID", "tbl_CALC"
    RequireColumn mapCalc, "IsSummary", "tbl_CALC"

    RequireColumn mapWBS, VTS_COL_ID, "tbl_WBS"
    RequireColumn mapWBS, VTS_COL_WBS, "tbl_WBS"

    arrCalc = tblCalc.DataBodyRange.value
    arrWBS = tblWBS.DataBodyRange.value

    Set rowByCalcId = CreateObject("Scripting.Dictionary")
    Set idByWBS = CreateObject("Scripting.Dictionary")
    Set parentIdById = CreateObject("Scripting.Dictionary")
    Set childCountByParent = CreateObject("Scripting.Dictionary")

    For r = 1 To UBound(arrCalc, 1)
        idVal = Trim$(CStr(arrCalc(r, mapCalc("ID"))))
        If idVal <> "" Then rowByCalcId(idVal) = r
    Next r

    For r = 1 To UBound(arrWBS, 1)
        idVal = Trim$(CStr(arrWBS(r, mapWBS(VTS_COL_ID))))
        wbsVal = NormalizeWBS(arrWBS(r, mapWBS(VTS_COL_WBS)))
        If idVal <> "" And wbsVal <> "" Then idByWBS(wbsVal) = idVal
    Next r

    For r = 1 To UBound(arrWBS, 1)
        idVal = Trim$(CStr(arrWBS(r, mapWBS(VTS_COL_ID))))
        wbsVal = NormalizeWBS(arrWBS(r, mapWBS(VTS_COL_WBS)))

        If idVal <> "" And wbsVal <> "" Then
            parentWbs = GetParentWBS(wbsVal)
            parentId = ""

            If parentWbs <> "" Then
                If idByWBS.Exists(parentWbs) Then
                    parentId = CStr(idByWBS(parentWbs))
                    parentIdById(idVal) = parentId
                    childCountByParent(parentId) = CLng(GetDictValueAsLong(childCountByParent, parentId)) + 1
                End If
            End If
        End If
    Next r

    For r = 1 To UBound(arrCalc, 1)
        idVal = Trim$(CStr(arrCalc(r, mapCalc("ID"))))

        If idVal <> "" Then
            If parentIdById.Exists(idVal) Then
                arrCalc(r, mapCalc("ParentID")) = CStr(parentIdById(idVal))
            Else
                arrCalc(r, mapCalc("ParentID")) = ""
            End If

            If childCountByParent.Exists(idVal) Then
                arrCalc(r, mapCalc("IsSummary")) = True
            Else
                arrCalc(r, mapCalc("IsSummary")) = False
            End If
        Else
            arrCalc(r, mapCalc("ParentID")) = ""
            arrCalc(r, mapCalc("IsSummary")) = False
        End If
    Next r

    tblCalc.ListColumns("ParentID").DataBodyRange.value = GetSingleColumnArray(arrCalc, mapCalc("ParentID"))
    tblCalc.ListColumns("IsSummary").DataBodyRange.value = GetSingleColumnArray(arrCalc, mapCalc("IsSummary"))

End Sub

' Développe les liens canoniques entre synthèses en relations entre feuilles, élimine les doublons et conserve l'ID de synthèse d'origine du prédécesseur pour les règles qui en dépendent.
Public Function BuildCoreLinksBySucc_FromLogicLinksTable_Expanded( _
    ByVal tblCalc As ListObject) As Object

    Dim perfScope As clsPerfScope
    Dim mapCalc As Object
    Dim arrCalc As Variant
    Dim network As clsParsedPlanningNetwork
    Dim link As clsParsedPlanningLink
    Dim linksBySuccId As Object
    Dim rowById As Object
    Dim directChildrenById As Object
    Dim leafDescCache As Object
    Dim dedupe As Object
    Dim r As Long
    Dim succIdRaw As String
    Dim predIdRaw As String
    Dim linkType As String
    Dim lagVal As Double
    Dim succLeafs As Collection
    Dim predLeafs As Collection
    Dim succLeaf As Variant
    Dim predLeaf As Variant
    Dim predRowIdx As Long
    Dim predIsSummary As Boolean
    Dim summarySourceId As String
    Dim key As String

    Set perfScope = Profiler_BeginScope("BuildCoreLinksBySucc_FromLogicLinksTable_Expanded", "Network Build")
    Set linksBySuccId = Core_CreateLinksBySucc()
    Set dedupe = CreateObject("Scripting.Dictionary")
    Set network = ParsedPlanningNetwork_LoadCanonical()
    Set mapCalc = CanonicalIdentity_BuildColumnMap(tblCalc)

    If Not network.HasColumn("Succ ID") Then Err.Raise vbObjectError + 901, "RequireColumn", CalcCoreProd_MissingColumnMessage("tbl_LOGIC_LINKS", "Succ ID")
    If Not network.HasColumn("Pred ID") Then Err.Raise vbObjectError + 901, "RequireColumn", CalcCoreProd_MissingColumnMessage("tbl_LOGIC_LINKS", "Pred ID")
    If Not network.HasColumn("Link Type") Then Err.Raise vbObjectError + 901, "RequireColumn", CalcCoreProd_MissingColumnMessage("tbl_LOGIC_LINKS", "Link Type")
    If Not network.HasColumn("Lag") Then Err.Raise vbObjectError + 901, "RequireColumn", CalcCoreProd_MissingColumnMessage("tbl_LOGIC_LINKS", "Lag")

    RequireColumn mapCalc, "ID", "tbl_CALC"
    RequireColumn mapCalc, "ParentID", "tbl_CALC"
    RequireColumn mapCalc, "IsSummary", "tbl_CALC"

    If network.Count = 0 Then
        Set BuildCoreLinksBySucc_FromLogicLinksTable_Expanded = linksBySuccId
        Exit Function
    End If

    arrCalc = tblCalc.DataBodyRange.value

    Set rowById = Core_BuildRowById(arrCalc, mapCalc)
    Set directChildrenById = Core_BuildDirectChildrenById(arrCalc, mapCalc, rowById)
    Set leafDescCache = CreateObject("Scripting.Dictionary")

    For r = 1 To network.Count

        Set link = network.Item(r)
        succIdRaw = link.SuccId
        predIdRaw = link.PredId
        linkType = link.LinkType
        lagVal = link.Lag

        If succIdRaw <> "" And predIdRaw <> "" Then

            predIsSummary = False
            summarySourceId = ""

            If rowById.Exists(predIdRaw) Then
                predRowIdx = CLng(rowById(predIdRaw))

                If Core_IsSummaryRow(arrCalc, predRowIdx, mapCalc) Then
                    predIsSummary = True
                    summarySourceId = predIdRaw
                End If
            End If

            Set succLeafs = GetLeafTargetsForNode(succIdRaw, arrCalc, mapCalc, rowById, directChildrenById, leafDescCache)
            Set predLeafs = GetLeafTargetsForNode(predIdRaw, arrCalc, mapCalc, rowById, directChildrenById, leafDescCache)

            For Each succLeaf In succLeafs
                For Each predLeaf In predLeafs

                    key = CStr(succLeaf) & "|" & _
                          CStr(predLeaf) & "|" & _
                          linkType & "|" & _
                          CStr(lagVal) & "|" & _
                          summarySourceId

                    If Not dedupe.Exists(key) Then
                        dedupe(key) = True

                        If predIsSummary Then
                            Core_AddLink linksBySuccId, CStr(succLeaf), CStr(predLeaf), linkType, lagVal, summarySourceId
                        Else
                            Core_AddLink linksBySuccId, CStr(succLeaf), CStr(predLeaf), linkType, lagVal
                        End If
                    End If

                Next predLeaf
            Next succLeaf

        End If
    Next r

    Set BuildCoreLinksBySucc_FromLogicLinksTable_Expanded = linksBySuccId

End Function

' Remplace une synthèse connue par ses feuilles ; conserve une tâche ordinaire ou un ID absent de CALC pour laisser les contrôles ultérieurs diagnostiquer cet ID.
Private Function GetLeafTargetsForNode( _
    ByVal nodeId As String, _
    ByRef arrCalc As Variant, _
    ByVal mapCalc As Object, _
    ByVal rowById As Object, _
    ByVal directChildrenById As Object, _
    ByVal leafDescCache As Object) As Collection

    Dim perfScope As clsPerfScope

    Dim result As Collection
    Dim rowIdx As Long

    Set perfScope = Profiler_BeginScope("GetLeafTargetsForNode", "Network Build")

    Set result = New Collection

    If nodeId = "" Then
        Set GetLeafTargetsForNode = result
        Exit Function
    End If

    If Not rowById.Exists(nodeId) Then
        result.Add nodeId
        Set GetLeafTargetsForNode = result
        Exit Function
    End If

    rowIdx = CLng(rowById(nodeId))

    If Core_IsSummaryRow(arrCalc, rowIdx, mapCalc) Then
        Set result = CoreWrapper_GetLeafDescendantsFromCalc(nodeId, arrCalc, mapCalc, rowById, directChildrenById, leafDescCache)
    Else
        result.Add nodeId
    End If

    Set GetLeafTargetsForNode = result

End Function

' Parcourt la hiérarchie CALC pour réunir les feuilles d'une synthèse et mémorise une copie de ce résultat afin de réutiliser les développements suivants.
Private Function CoreWrapper_GetLeafDescendantsFromCalc( _
    ByVal startId As String, _
    ByRef arrCalc As Variant, _
    ByVal mapCalc As Object, _
    ByVal rowById As Object, _
    ByVal directChildrenById As Object, _
    ByVal leafDescCache As Object) As Collection

    Dim perfScope As clsPerfScope

    Dim result As Collection
    Dim q As Collection
    Dim currentId As Variant
    Dim childId As Variant
    Dim rowIdx As Long

    Set perfScope = Profiler_BeginScope("CoreWrapper_GetLeafDescendantsFromCalc", "Network Scan")

    If leafDescCache.Exists(startId) Then
        Set CoreWrapper_GetLeafDescendantsFromCalc = CloneStringCollection(leafDescCache(startId))
        Exit Function
    End If

    Set result = New Collection
    Set q = New Collection
    q.Add startId

    Do While q.Count > 0
        currentId = q(1)
        q.Remove 1

        If rowById.Exists(CStr(currentId)) Then
            rowIdx = CLng(rowById(CStr(currentId)))

            If Core_IsSummaryRow(arrCalc, rowIdx, mapCalc) Then
                If directChildrenById.Exists(CStr(currentId)) Then
                    For Each childId In directChildrenById(CStr(currentId))
                        q.Add CStr(childId)
                    Next childId
                End If
            Else
                result.Add CStr(currentId)
            End If
        End If
    Loop

    Set leafDescCache(startId) = CloneStringCollection(result)
    Set CoreWrapper_GetLeafDescendantsFromCalc = result

End Function

' Copie les identifiants d'une collection pour éviter qu'un appelant ne modifie la collection conservée dans le cache de descendants.
Private Function CloneStringCollection(ByVal sourceCol As Collection) As Collection

    Dim result As Collection
    Dim item As Variant

    Set result = New Collection

    For Each item In sourceCol
        result.Add CStr(item)
    Next item

    Set CloneStringCollection = result

End Function

' Interrompt la préparation lorsqu'une colonne requise manque, avec un diagnostic indiquant table et colonne.
Private Sub RequireColumn( _
    ByVal mapCol As Object, _
    ByVal colName As String, _
    ByVal tableName As String)

    If Not mapCol.Exists(colName) Then
        Err.Raise vbObjectError + 901, "RequireColumn", _
            CalcCoreProd_MissingColumnMessage(tableName, colName)
    End If

End Sub


' Formate le message bilingue commun qui situe une colonne absente de la préparation Core.
Private Function CalcCoreProd_MissingColumnMessage(ByVal tableName As String, ByVal columnName As String) As String
    CalcCoreProd_MissingColumnMessage = PlanningMessageText_Format("DIAG.TECH.MISSING_COLUMN", _
        TextCatalog_Arguments("Table", tableName, "Column", columnName), _
        TextCatalog_Arguments("Table", tableName, "Column", columnName))
End Function

' Extrait une colonne du tableau de travail sous forme de matrice à une colonne pour l'écrire en bloc dans Excel.
Private Function GetSingleColumnArray( _
    ByRef dataArr As Variant, _
    ByVal colIdx As Long) As Variant

    Dim outArr() As Variant
    Dim r As Long
    Dim rowCount As Long

    rowCount = UBound(dataArr, 1)
    ReDim outArr(1 To rowCount, 1 To 1)

    For r = 1 To rowCount
        outArr(r, 1) = dataArr(r, colIdx)
    Next r

    GetSingleColumnArray = outArr

End Function

' Lit un compteur de dictionnaire en entier et prend zéro pour une clé absente, notamment lors du décompte d'enfants.
Private Function GetDictValueAsLong( _
    ByVal dictObj As Object, _
    ByVal key As String) As Long

    If dictObj.Exists(key) Then
        GetDictValueAsLong = CLng(dictObj(key))
    Else
        GetDictValueAsLong = 0
    End If

End Function

' Prépare une collection d'un message localisé puis la remet à la console commune pour les résultats du pilote.
Private Sub CalcCoreProd_ShowConsoleMessage( _
    ByVal msgType As String, _
    ByVal messageKey As String, _
    Optional ByVal namedArguments As Object = Nothing)

    Dim consoleMessages As Collection

    Set consoleMessages = New Collection

    CalcBridge_AddConsoleMessage consoleMessages, _
        msgType, _
        PlanningMessageText_Format(messageKey, namedArguments, namedArguments)

    CalcBridge_ShowPlanningConsole consoleMessages

End Sub
