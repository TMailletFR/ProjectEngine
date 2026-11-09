Attribute VB_Name = "mod_CanonicalIdentityIndex"
Option Explicit

' Nom et mission : mod_CanonicalIdentityIndex fournit des correspondances partagées entre identifiants, codes WBS, colonnes et lignes.
' Responsabilité : il prépare des vues de lecture non modifiables à partir de WBS, CALC ou de tableaux fournis, et contrôle la forme canonique d'un identifiant lorsqu'on le lui demande.
' Entrées : tables WBS ou CALC, tableaux lus en bloc, correspondances de colonnes et valeurs d'identifiant à contrôler.
' Sorties : index en lecture seule des colonnes, WBS, positions de ligne et indications de logique de pilotage.
' Interactions : le schéma des tables visibles résout les titres traduits et clsCanonicalReadOnlyMap protège les correspondances remises aux consommateurs.
' Limites : il ne calcule ni ne modifie les données métier ; les constructions d'index ne constituent pas une validation d'unicité, une clé répétée remplaçant actuellement sa valeur précédente.


'===============================================================================
' DOMAINE / DOMAIN : Canonical Read Models
'
' FR
' Possede les index immuables ID/WBS/lignes et la map Driving Logic partages par les lecteurs canoniques.
' Ne doit pas contourner les contrats publics des autres domaines.
'
' EN
' Owns immutable ID/WBS/row indexes and the shared Driving Logic map used by canonical readers.
' Must not bypass public contracts owned by other domains.
'
' CONTRATS / CONTRACTS : CanonicalIdentity_BuildColumnMap, CanonicalIdentity_BuildWbsToIdMap, CanonicalIdentity_GetWbsToIdMap, CanonicalIdentity_BuildCalcRowById, CanonicalIdentity_GetDrivingLogicByIdMap, CanonicalIdentity_GetWbsRowByIdMap, CanonicalIdentity_GetCalcRowByIdMap, CanonicalIdentity_GetWbsByIdMap
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


' Canonical structural read model for tbl_WBS and tbl_CALC identities.
' It owns normalization and indexing only: no business calculation, UI or write.

Private Const CANONICAL_WBS_SHEET As String = "WBS"
Private Const CANONICAL_WBS_TABLE As String = "tbl_WBS"
Private Const CANONICAL_CALC_SHEET As String = "CALC"
Private Const CANONICAL_CALC_TABLE As String = "tbl_CALC"

' Validate before CLng: rounding or alias spellings must not merge identities.

' Accepte un identifiant entier de 1 à 1048575 dont la représentation textuelle est déjà canonique, et refuse notamment les dates, booléens et zéros initiaux.
Public Function CanonicalIdentity_TryTaskId(ByVal value As Variant, ByRef idKey As String) As Boolean
    Dim number As Double
    idKey = ""
    On Error GoTo Invalid
    If IsError(value) Or IsNull(value) Or IsEmpty(value) Then Exit Function
    If VarType(value) = vbBoolean Or VarType(value) = vbDate Then Exit Function
    If Not IsNumeric(value) Then Exit Function
    number = CDbl(value)
    If number < 1# Or number > 1048575# Then Exit Function
    If number <> Fix(number) Then Exit Function
    idKey = CStr(CLng(number))
    If Trim$(CStr(value)) <> idKey Then GoTo Invalid
    CanonicalIdentity_TryTaskId = True
    Exit Function
Invalid:
    idKey = ""
End Function

' Associe chaque champ à sa colonne, via le schéma pour les tables visibles ou les en-têtes physiques pour les tables techniques, puis protège le résultat en lecture seule.
Public Function CanonicalIdentity_BuildColumnMap(ByVal tbl As ListObject) As Object

    Dim perfScope As clsPerfScope
    Dim values As Object
    Dim i As Long

    Set perfScope = Profiler_BeginScope("CanonicalIdentity_BuildColumnMap", "Excel Metadata")
    If SchemaIsVisibleTable(tbl.Name) Then
        Set values = SchemaBuildColumnKeyMap(tbl, tbl.Name)
    Else
        Set values = CreateObject("Scripting.Dictionary")

        For i = 1 To tbl.ListColumns.Count
            values(tbl.ListColumns(i).Name) = i
        Next i
    End If

    Set CanonicalIdentity_BuildColumnMap = CanonicalIdentity_Freeze(values)

End Function

' Associe les WBS normalisées aux identifiants non vides en lisant la table une fois ; une WBS répétée conserve ici la dernière valeur rencontrée.
Public Function CanonicalIdentity_BuildWbsToIdMap( _
    ByVal tblWBS As ListObject, _
    ByVal mapWBS As Object) As Object

    Dim perfScope As clsPerfScope
    Dim values As Object
    Dim arr As Variant
    Dim r As Long
    Dim wbsVal As String
    Dim idVal As String

    Set perfScope = Profiler_BeginScope("CanonicalIdentity_BuildWbsToIdMap", "Dictionary")
    Set values = CreateObject("Scripting.Dictionary")

    If Not tblWBS.DataBodyRange Is Nothing Then
        arr = tblWBS.DataBodyRange.value

        For r = 1 To UBound(arr, 1)
            wbsVal = NormalizeWBS(CStr(arr(r, mapWBS(VTS_COL_WBS))))
            idVal = Trim$(CStr(arr(r, mapWBS(VTS_COL_ID))))

            If wbsVal <> "" And idVal <> "" Then
                values(wbsVal) = idVal
            End If
        Next r
    End If

    Set CanonicalIdentity_BuildWbsToIdMap = CanonicalIdentity_Freeze(values)

End Function

' Prépare la correspondance WBS vers identifiant depuis la table WBS courante et ses colonnes reconnues.
Public Function CanonicalIdentity_GetWbsToIdMap() As Object

    Dim tblWBS As ListObject
    Dim mapWBS As Object

    Set tblWBS = ThisWorkbook.Worksheets(CANONICAL_WBS_SHEET).ListObjects(CANONICAL_WBS_TABLE)
    Set mapWBS = CanonicalIdentity_BuildColumnMap(tblWBS)
    Set CanonicalIdentity_GetWbsToIdMap = CanonicalIdentity_BuildWbsToIdMap(tblWBS, mapWBS)

End Function

' Indexe les positions des identifiants non vides d'un tableau fourni, puis rend cette correspondance non modifiable aux consommateurs.
Public Function CanonicalIdentity_BuildCalcRowById( _
    ByRef arrCalc As Variant, _
    ByVal mapCalc As Object) As Object

    Dim perfScope As clsPerfScope
    Dim values As Object
    Dim r As Long
    Dim idVal As String

    Set perfScope = Profiler_BeginScope("CanonicalIdentity_BuildCalcRowById", "Dictionary")
    Set values = CreateObject("Scripting.Dictionary")

    For r = 1 To UBound(arrCalc, 1)
        idVal = Trim$(CStr(arrCalc(r, mapCalc("ID"))))
        If idVal <> "" Then values(idVal) = r
    Next r

    Set CanonicalIdentity_BuildCalcRowById = CanonicalIdentity_Freeze(values)

End Function

' Lit dans CALC l'indication de logique de pilotage de chaque tâche et la normalise en majuscules pour les lecteurs.
Public Function CanonicalIdentity_GetDrivingLogicByIdMap() As Object

    Dim perfScope As clsPerfScope
    Dim tblCalc As ListObject
    Dim mapCalc As Object
    Dim values As Object
    Dim arr As Variant
    Dim r As Long
    Dim idVal As String

    Set perfScope = Profiler_BeginScope("CanonicalIdentity_GetDrivingLogicByIdMap", "Excel Read")
    Set values = CreateObject("Scripting.Dictionary")
    Set tblCalc = ThisWorkbook.Worksheets(CANONICAL_CALC_SHEET).ListObjects(CANONICAL_CALC_TABLE)

    If Not tblCalc.DataBodyRange Is Nothing Then
        Set mapCalc = CanonicalIdentity_BuildColumnMap(tblCalc)
        arr = tblCalc.DataBodyRange.value

        For r = 1 To UBound(arr, 1)
            idVal = Trim$(CStr(arr(r, mapCalc("ID"))))
            If idVal <> "" Then
                values(idVal) = UCase$(Trim$(CStr(arr(r, mapCalc("Driving Logic")))))
            End If
        Next r
    End If

    Set CanonicalIdentity_GetDrivingLogicByIdMap = CanonicalIdentity_Freeze(values)

End Function

' Retrouve par identifiant les positions de lignes WBS ; une table sans données donne un index vide protégé.
Public Function CanonicalIdentity_GetWbsRowByIdMap() As Object

    Dim tblWBS As ListObject
    Dim mapWBS As Object
    Dim arr As Variant

    Set tblWBS = ThisWorkbook.Worksheets(CANONICAL_WBS_SHEET).ListObjects(CANONICAL_WBS_TABLE)
    Set mapWBS = CanonicalIdentity_BuildColumnMap(tblWBS)

    If tblWBS.DataBodyRange Is Nothing Then
        Set CanonicalIdentity_GetWbsRowByIdMap = CanonicalIdentity_EmptyMap()
    Else
        arr = tblWBS.DataBodyRange.value
        Set CanonicalIdentity_GetWbsRowByIdMap = CanonicalIdentity_BuildRowById(arr, mapWBS)
    End If

End Function

' Retrouve par identifiant les positions des lignes CALC et rend une correspondance vide si aucun résultat n'est présent.
Public Function CanonicalIdentity_GetCalcRowByIdMap() As Object

    Dim tblCalc As ListObject
    Dim mapCalc As Object
    Dim arr As Variant

    Set tblCalc = ThisWorkbook.Worksheets(CANONICAL_CALC_SHEET).ListObjects(CANONICAL_CALC_TABLE)
    Set mapCalc = CanonicalIdentity_BuildColumnMap(tblCalc)

    If tblCalc.DataBodyRange Is Nothing Then
        Set CanonicalIdentity_GetCalcRowByIdMap = CanonicalIdentity_EmptyMap()
    Else
        arr = tblCalc.DataBodyRange.value
        Set CanonicalIdentity_GetCalcRowByIdMap = CanonicalIdentity_BuildRowById(arr, mapCalc)
    End If

End Function

' Associe à chaque identifiant WBS non vide son code WBS normalisé, y compris lorsque ce code reste vide.
Public Function CanonicalIdentity_GetWbsByIdMap() As Object

    Dim tblWBS As ListObject
    Dim mapWBS As Object
    Dim values As Object
    Dim arr As Variant
    Dim r As Long
    Dim idVal As String

    Set values = CreateObject("Scripting.Dictionary")
    Set tblWBS = ThisWorkbook.Worksheets(CANONICAL_WBS_SHEET).ListObjects(CANONICAL_WBS_TABLE)

    If Not tblWBS.DataBodyRange Is Nothing Then
        Set mapWBS = CanonicalIdentity_BuildColumnMap(tblWBS)
        arr = tblWBS.DataBodyRange.value

        For r = 1 To UBound(arr, 1)
            idVal = Trim$(CStr(arr(r, mapWBS(VTS_COL_ID))))
            If idVal <> "" Then values(idVal) = NormalizeWBS(CStr(arr(r, mapWBS(VTS_COL_WBS))))
        Next r
    End If

    Set CanonicalIdentity_GetWbsByIdMap = CanonicalIdentity_Freeze(values)

End Function

' Réutilise la construction commune des positions par identifiant pour un tableau source sans introduire une autre règle d'indexation.
Private Function CanonicalIdentity_BuildRowById( _
    ByRef sourceData As Variant, _
    ByVal columnMap As Object) As Object

    Set CanonicalIdentity_BuildRowById = CanonicalIdentity_BuildCalcRowById(sourceData, columnMap)

End Function

' Crée une correspondance vide avec le même contrat de lecture seule que les index remplis.
Private Function CanonicalIdentity_EmptyMap() As Object

    Dim values As Object

    Set values = CreateObject("Scripting.Dictionary")
    Set CanonicalIdentity_EmptyMap = CanonicalIdentity_Freeze(values)

End Function

' Copie les valeurs préparées dans un objet de lecture seule afin que les consommateurs ne puissent pas modifier l'index partagé.
Private Function CanonicalIdentity_Freeze(ByVal values As Object) As Object

    Dim readOnlyMap As clsCanonicalReadOnlyMap

    Set readOnlyMap = New clsCanonicalReadOnlyMap
    readOnlyMap.InitializeFrom values
    Set CanonicalIdentity_Freeze = readOnlyMap

End Function
