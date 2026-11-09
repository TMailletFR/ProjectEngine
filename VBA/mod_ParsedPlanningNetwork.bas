Attribute VB_Name = "mod_ParsedPlanningNetwork"
Option Explicit

' Nom et mission : mod_ParsedPlanningNetwork prépare une vue ordonnée de lecture des liens canoniques du planning.
' Responsabilité : il lit chaque ligne de LOGIC_LINKS et construit des objets de lien non modifiables avec identités, WBS, type, décalage et provenance.
' Entrées : table tbl_LOGIC_LINKS du classeur courant ou table explicitement fournie.
' Sorties : objet clsParsedPlanningNetwork contenant les liens dans l'ordre de la table et la correspondance des colonnes disponibles.
' Interactions : CanonicalIdentity résout les colonnes ; les contrôles avant calcul, le calcul et les lecteurs Gantt consomment cette vue structurelle.
' Limites : il ne filtre pas les lignes et ne valide pas la cohérence métier du réseau ; un type présent mais vide devient FS et un décalage absent ou non numérique devient zéro.


'===============================================================================
' DOMAINE / DOMAIN : Parsed Planning Network
'
' FR
' Lit LOGIC_LINKS et construit le reseau canonique de records immuables Succ/Pred/Type/Lag.
' Ne doit pas contourner les contrats publics des autres domaines.
'
' EN
' Reads LOGIC_LINKS and builds the canonical network of immutable Succ/Pred/Type/Lag records.
' Must not bypass public contracts owned by other domains.
'
' CONTRATS / CONTRACTS : ParsedPlanningNetwork_LoadCanonical, ParsedPlanningNetwork_ParseTable
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


Private Const NETWORK_CALC_SHEET As String = "CALC"
Private Const NETWORK_LINKS_TABLE As String = "tbl_LOGIC_LINKS"

' Charge la table canonique des dépendances dans CALC et en remet une vue structurelle ordonnée non modifiable.
Public Function ParsedPlanningNetwork_LoadCanonical() As clsParsedPlanningNetwork

    Dim tblLinks As ListObject

    Set tblLinks = ThisWorkbook.Worksheets(NETWORK_CALC_SHEET).ListObjects(NETWORK_LINKS_TABLE)
    Set ParsedPlanningNetwork_LoadCanonical = ParsedPlanningNetwork_ParseTable(tblLinks)

End Function

' Lit la table en bloc et construit un objet pour chaque lien, en conservant aussi le type brut et la provenance ; n'applique ni filtrage ni validation métier.
Public Function ParsedPlanningNetwork_ParseTable( _
    ByVal tblLinks As ListObject) As clsParsedPlanningNetwork

    Dim perfScope As clsPerfScope
    Dim columns As Object
    Dim links As Collection
    Dim network As clsParsedPlanningNetwork
    Dim link As clsParsedPlanningLink
    Dim sourceData As Variant
    Dim r As Long
    Dim succId As String
    Dim succWbs As String
    Dim predId As String
    Dim predWbs As String
    Dim rawLinkType As String
    Dim linkType As String
    Dim lag As Double
    Dim rawToken As String
    Dim expandedFrom As String

    Set perfScope = Profiler_BeginScope("ParsedPlanningNetwork_ParseTable", "Excel Read")
    Set links = New Collection
    Set columns = CanonicalIdentity_BuildColumnMap(tblLinks)

    If Not tblLinks.DataBodyRange Is Nothing Then
        sourceData = tblLinks.DataBodyRange.value

        For r = 1 To UBound(sourceData, 1)
            succId = ParsedPlanningNetwork_StringValue(sourceData, r, columns, "Succ ID", False)
            succWbs = ParsedPlanningNetwork_StringValue(sourceData, r, columns, "Succ WBS", True)
            predId = ParsedPlanningNetwork_StringValue(sourceData, r, columns, "Pred ID", False)
            predWbs = ParsedPlanningNetwork_StringValue(sourceData, r, columns, "Pred WBS", True)
            rawLinkType = UCase$(ParsedPlanningNetwork_StringValue(sourceData, r, columns, "Link Type", False))
            linkType = rawLinkType
            If columns.Exists("Link Type") And linkType = "" Then linkType = "FS"
            lag = ParsedPlanningNetwork_LagValue(sourceData, r, columns)
            rawToken = ParsedPlanningNetwork_StringValue(sourceData, r, columns, "Raw Token", False)
            expandedFrom = ParsedPlanningNetwork_StringValue(sourceData, r, columns, "Expanded From", False)

            Set link = New clsParsedPlanningLink
            link.Initialize r, succId, succWbs, predId, predWbs, rawLinkType, linkType, lag, rawToken, expandedFrom
            links.Add link
        Next r
    End If

    Set network = New clsParsedPlanningNetwork
    network.InitializeNetworkFrom links, columns
    Set ParsedPlanningNetwork_ParseTable = network

End Function

' Extrait un champ textuel disponible, retire ses espaces de bord et normalise le code WBS uniquement si l'appelant le demande.
Private Function ParsedPlanningNetwork_StringValue( _
    ByRef sourceData As Variant, _
    ByVal rowIndex As Long, _
    ByVal columns As Object, _
    ByVal columnName As String, _
    ByVal shouldNormalizeWbs As Boolean) As String

    Dim value As String

    If Not columns.Exists(columnName) Then Exit Function
    value = Trim$(CStr(sourceData(rowIndex, columns(columnName))))
    If shouldNormalizeWbs Then value = NormalizeWBS(value)
    ParsedPlanningNetwork_StringValue = value

End Function

' Lit un décalage numérique de lien et laisse zéro lorsque la colonne manque ou que sa valeur n'est pas numérique.
Private Function ParsedPlanningNetwork_LagValue( _
    ByRef sourceData As Variant, _
    ByVal rowIndex As Long, _
    ByVal columns As Object) As Double

    If Not columns.Exists("Lag") Then Exit Function
    If IsNumeric(sourceData(rowIndex, columns("Lag"))) Then
        ParsedPlanningNetwork_LagValue = CDbl(sourceData(rowIndex, columns("Lag")))
    End If

End Function
