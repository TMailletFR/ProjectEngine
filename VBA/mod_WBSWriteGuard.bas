Attribute VB_Name = "mod_WBSWriteGuard"
Option Explicit

' Nom et mission : mod_WBSWriteGuard décrit les autorisations temporaires d'écriture dans les colonnes de résultats WBS.
' Responsabilité : empiler des autorisations identifiées par un jeton, une origine et une liste exacte de colonnes, puis contrôler leur fermeture dans l'ordre inverse.
' Entrées : nom du producteur, noms physiques des colonnes autorisées et jeton de fermeture.
' Sorties : jeton d'autorisation, état actif et réponses de contrôle utilisées par les événements WBS.
' Interactions : les producteurs de sorties ouvrent et ferment leur autorisation ; mod_WBSEvents consulte uniquement l'autorisation au sommet de la pile.
' Limites : n'écrit aucune cellule et ne protège pas les données si le contrôle d'événement n'est pas exécuté ; les autorisations imbriquées ne fusionnent pas leurs listes de colonnes.


'===============================================================================
' DOMAINE / DOMAIN : WBS Mutation Guard
'
' FR
' Possede les scopes tokenises qui autorisent temporairement les ecritures moteur dans WBS.
' Ne realise aucune ecriture et ne ferme jamais un scope non possede.
'
' EN
' Owns tokenized scopes that temporarily authorize engine writes to WBS.
' Performs no write and never closes an unowned scope.
'
' CONTRATS / CONTRACTS : OpenAuthorizedWBSWriteScope, CloseAuthorizedWBSWriteScope, BeginAuthorizedWBSWrite, EndAuthorizedWBSWrite, IsAuthorizedWBSWriteActive, GetAuthorizedWBSWriteSource, IsAuthorizedWBSColumn
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


Private gWBSWriteScopes As Collection
Private gNextWBSWriteScopeToken As Long

' Empile une autorisation limitée aux colonnes reçues et renvoie son jeton pour que le producteur ferme précisément cette autorisation.
Public Function OpenAuthorizedWBSWriteScope( _
    ByVal sourceName As String, _
    ByVal allowedColumnNames As Variant) As Long

    Dim allowedColumns As Object
    Dim scopeFrame As Object
    Dim i As Long

    EnsureWBSWriteGuardScopes

    gNextWBSWriteScopeToken = gNextWBSWriteScopeToken + 1
    If gNextWBSWriteScopeToken <= 0 Then gNextWBSWriteScopeToken = 1

    Set allowedColumns = CreateObject("Scripting.Dictionary")
    For i = LBound(allowedColumnNames) To UBound(allowedColumnNames)
        allowedColumns(CStr(allowedColumnNames(i))) = True
    Next i

    Set scopeFrame = CreateObject("Scripting.Dictionary")
    scopeFrame("Token") = gNextWBSWriteScopeToken
    scopeFrame("Source") = CStr(sourceName)
    Set scopeFrame("AllowedColumns") = allowedColumns
    gWBSWriteScopes.Add scopeFrame

    OpenAuthorizedWBSWriteScope = gNextWBSWriteScopeToken

End Function

' Ferme uniquement l'autorisation située au sommet et portant le jeton fourni ; signale une pile vide ou une fermeture dans le mauvais ordre.
Public Sub CloseAuthorizedWBSWriteScope(ByVal scopeToken As Long)

    Dim scopeFrame As Object
    Dim activeToken As Long

    If scopeToken = 0 Then Exit Sub

    EnsureWBSWriteGuardScopes

    If gWBSWriteScopes.Count = 0 Then
        Err.Raise vbObjectError + 9620, "CloseAuthorizedWBSWriteScope", _
            PlanningMessageText_Format("WBS.ERROR.NO_WRITE_SCOPE", _
                TextCatalog_Arguments("Token", CStr(scopeToken)), TextCatalog_Arguments("Token", CStr(scopeToken)))
    End If

    Set scopeFrame = gWBSWriteScopes(gWBSWriteScopes.Count)
    activeToken = CLng(scopeFrame("Token"))

    If activeToken <> scopeToken Then
        Err.Raise vbObjectError + 9621, "CloseAuthorizedWBSWriteScope", _
            PlanningMessageText_Format("WBS.ERROR.WRITE_SCOPE_ORDER", _
                TextCatalog_Arguments("ActiveToken", CStr(activeToken), "RequestedToken", CStr(scopeToken)), _
                TextCatalog_Arguments("ActiveToken", CStr(activeToken), "RequestedToken", CStr(scopeToken)))
    End If

    gWBSWriteScopes.Remove gWBSWriteScopes.Count

End Sub

' Conserve l'ancienne entrée sans retour de jeton en ouvrant la même autorisation ciblée que le service principal.
Public Sub BeginAuthorizedWBSWrite( _
    ByVal sourceName As String, _
    ByVal allowedColumnNames As Variant)

    Dim ignoredToken As Long

    ignoredToken = OpenAuthorizedWBSWriteScope(sourceName, allowedColumnNames)

End Sub

' Ferme l'autorisation actuellement au sommet pour les appelants de l'ancienne interface, sans rechercher d'autre autorisation dans la pile.
Public Sub EndAuthorizedWBSWrite()

    Dim scopeFrame As Object

    EnsureWBSWriteGuardScopes
    If gWBSWriteScopes.Count = 0 Then Exit Sub

    Set scopeFrame = gWBSWriteScopes(gWBSWriteScopes.Count)
    CloseAuthorizedWBSWriteScope CLng(scopeFrame("Token"))

End Sub

' Indique si au moins une autorisation temporaire d'écriture WBS est ouverte.
Public Function IsAuthorizedWBSWriteActive() As Boolean

    EnsureWBSWriteGuardScopes
    IsAuthorizedWBSWriteActive = (gWBSWriteScopes.Count > 0)

End Function

' Restitue l'origine de l'autorisation au sommet pour attribuer une écriture ou un refus au bon producteur.
Public Function GetAuthorizedWBSWriteSource() As String

    Dim scopeFrame As Object

    EnsureWBSWriteGuardScopes
    If gWBSWriteScopes.Count = 0 Then Exit Function

    Set scopeFrame = gWBSWriteScopes(gWBSWriteScopes.Count)
    GetAuthorizedWBSWriteSource = CStr(scopeFrame("Source"))

End Function

' Vérifie si le nom physique de colonne appartient à l'autorisation actuellement au sommet, sans consulter les autorisations englobantes.
Public Function IsAuthorizedWBSColumn(ByVal columnName As String) As Boolean

    Dim scopeFrame As Object
    Dim allowedColumns As Object

    EnsureWBSWriteGuardScopes
    If gWBSWriteScopes.Count = 0 Then Exit Function

    Set scopeFrame = gWBSWriteScopes(gWBSWriteScopes.Count)
    Set allowedColumns = scopeFrame("AllowedColumns")
    IsAuthorizedWBSColumn = allowedColumns.Exists(CStr(columnName))

End Function

' Crée la pile d'autorisations à sa première utilisation, sans ouvrir d'autorisation par défaut.
Private Sub EnsureWBSWriteGuardScopes()

    If gWBSWriteScopes Is Nothing Then Set gWBSWriteScopes = New Collection

End Sub
