Attribute VB_Name = "mod_ParsedNetworkHarness"
Option Explicit

' Nom et mission : mod_ParsedNetworkHarness contrôle explicitement la lecture structurée de la table des liens logiques.
' Responsabilité : compare les liens analysés aux lignes physiques de tbl_LOGIC_LINKS et teste le refus d'ajout au réseau retourné.
' Entrées : table des liens de CALC sur une copie de test et correspondance canonique de ses colonnes.
' Sorties : verdict textuel PASS ou FAIL avec la première erreur rencontrée.
' Interactions : ParsedPlanningNetwork_ParseTable produit les objets clsParsedPlanningNetwork et clsParsedPlanningLink ; CanonicalIdentity résout les colonnes sources.
' Limites : outil hors workflow produit ; vérifie la fidélité de lecture, l'ordre et un contrat de non-mutation, pas la validité métier des dépendances ni leur absence de cycle.


' Compare chaque lien analysé à sa ligne source, y compris les valeurs par défaut de type et de décalage, puis exige que le réseau refuse Add sans changer sa taille.
Public Function ParsedPlanningNetworkHarness_Smoke() As String

    Dim tblLinks As ListObject
    Dim columns As Object
    Dim network As clsParsedPlanningNetwork
    Dim link As clsParsedPlanningLink
    Dim arr As Variant
    Dim r As Long
    Dim expectedType As String
    Dim expectedLag As Double
    Dim countBefore As Long
    Dim mutationError As Long

    On Error GoTo Fail

    Set tblLinks = ThisWorkbook.Worksheets("CALC").ListObjects("tbl_LOGIC_LINKS")
    Set columns = CanonicalIdentity_BuildColumnMap(tblLinks)
    Set network = ParsedPlanningNetwork_ParseTable(tblLinks)

    If tblLinks.DataBodyRange Is Nothing Then
        ParsedPlanningNetworkHarness_Assert network.Count = 0, "empty table count"
    Else
        arr = tblLinks.DataBodyRange.value
        ParsedPlanningNetworkHarness_Assert network.Count = UBound(arr, 1), "row count parity"

        For r = 1 To network.Count
            Set link = network.Item(r)
            expectedType = UCase$(Trim$(CStr(arr(r, columns("Link Type")))))
            If expectedType = "" Then expectedType = "FS"
            expectedLag = 0#
            If IsNumeric(arr(r, columns("Lag"))) Then expectedLag = CDbl(arr(r, columns("Lag")))

            ParsedPlanningNetworkHarness_Assert link.RowIndex = r, "row order"
            ParsedPlanningNetworkHarness_Assert link.SuccId = Trim$(CStr(arr(r, columns("Succ ID")))), "Succ ID parity"
            ParsedPlanningNetworkHarness_Assert link.PredId = Trim$(CStr(arr(r, columns("Pred ID")))), "Pred ID parity"
            ParsedPlanningNetworkHarness_Assert link.LinkType = expectedType, "Link Type parity"
            ParsedPlanningNetworkHarness_Assert Abs(link.Lag - expectedLag) < 0.0000001, "Lag parity"
            If columns.Exists("Raw Token") Then
                ParsedPlanningNetworkHarness_Assert link.RawToken = Trim$(CStr(arr(r, columns("Raw Token")))), "Raw Token parity"
            End If
        Next r
    End If

    ParsedPlanningNetworkHarness_Assert network.HasColumn("Succ ID"), "Succ ID schema"
    ParsedPlanningNetworkHarness_Assert network.HasColumn("Pred ID"), "Pred ID schema"

    countBefore = network.Count
    On Error Resume Next
    CallByName network, "Add", VbMethod, Nothing
    mutationError = Err.Number
    Err.Clear
    On Error GoTo Fail
    ParsedPlanningNetworkHarness_Assert mutationError <> 0, "network rejects Add"
    ParsedPlanningNetworkHarness_Assert network.Count = countBefore, "network remains unchanged"

    ParsedPlanningNetworkHarness_Smoke = "PASS"
    Exit Function

Fail:
    ParsedPlanningNetworkHarness_Smoke = "FAIL: " & Err.Number & " - " & Err.Description

End Function

' Lève une erreur identifiant le contrat de lecture non respecté pour faire échouer le harnais.
Private Sub ParsedPlanningNetworkHarness_Assert(ByVal condition As Boolean, ByVal contractName As String)
    If Not condition Then Err.Raise vbObjectError + 3290, "ParsedPlanningNetworkHarness", contractName
End Sub
