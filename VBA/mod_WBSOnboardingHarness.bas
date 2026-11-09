Attribute VB_Name = "mod_WBSOnboardingHarness"
Option Explicit

' Nom et mission : mod_WBSOnboardingHarness expose des vérifications ciblées du guide et des textes d'aide WBS pour un banc de test externe.
' Responsabilité : rendre les erreurs du guide observables, vérifier son catalogue et provoquer un diagnostic de colonne absente.
' Entrées : table WBS d'une copie de test et catalogue français et anglais des tutoriels de colonnes.
' Sorties : chaînes de résultat ou descriptions d'erreur ; installation du guide et renommage temporaire d'une colonne pendant le test négatif.
' Interactions : WBS_EnsureOnboardingGuide installe les aides ; le schéma identifie les colonnes ; TextCatalogWBS fournit les tutoriels.
' Limites : uniquement sur copie ; ne valide pas l'apparence à l'écran. Le test négatif tente de rétablir le nom Task Name à la sortie, mais masque les erreurs de cette restauration.


'===============================================================================
' DOMAINE / DOMAIN : WBS Proof Harness
'
' FR
' Expose les preuves VBA necessaires au harnais non interactif du guide WBS.
' Ne contient aucune logique produit et ne doit etre appele que sur une copie.
'
' EN
' Exposes VBA proofs required by the noninteractive WBS onboarding harness.
' Contains no product logic and must only be called on a copy.
'
' CONTRATS / CONTRACTS : WBSOnboardingHarness_CaptureMissingColumnDiagnostic
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


' Appelle explicitement l'installation du guide WBS et convertit toute erreur en chaîne lisible par le banc de test ; PASS signifie ici absence d'erreur remontée.
Public Function WBSOnboardingHarness_RunAndCapture() As String
    On Error GoTo Failed
    WBS_EnsureOnboardingGuide
    WBSOnboardingHarness_RunAndCapture = "PASS"
    Exit Function

Failed:
    WBSOnboardingHarness_RunAndCapture = _
        "ERROR|" & CStr(Err.Number) & "|" & Err.Source & "|" & Err.Description
End Function


' Vérifie les trente-sept tutoriels attendus, l'absence voulue de tutoriel pour Cal et l'identité des textes français et anglais entre la source et le catalogue.
Public Function WBSOnboardingHarness_ValidateTutorialCatalog() As String

    Dim sourceMap As Object
    Dim columnKey As Variant
    Dim localizedPair As Variant
    Dim checkedCount As Long

    On Error GoTo Failed

    Set sourceMap = TextCatalogWBS_TutorialSourceMap()
    If sourceMap.Count <> 37 Then
        Err.Raise vbObjectError + 5580, _
            "WBSOnboardingHarness_ValidateTutorialCatalog", _
            "Expected 37 WBS tutorials; found " & CStr(sourceMap.Count) & "."
    End If
    If sourceMap.Exists(VTS_COL_CAL) Then
        Err.Raise vbObjectError + 5581, _
            "WBSOnboardingHarness_ValidateTutorialCatalog", _
            "Cal must remain the only WBS column without a tutorial."
    End If

    For Each columnKey In sourceMap.Keys
        localizedPair = sourceMap(CStr(columnKey))
        If StrComp( _
                CStr(localizedPair(0)), _
                TextCatalogWBS_TutorialText(CStr(columnKey), TEXT_LANGUAGE_FR), _
                vbBinaryCompare) <> 0 Then
            Err.Raise vbObjectError + 5582, _
                "WBSOnboardingHarness_ValidateTutorialCatalog", _
                "French tutorial mismatch for " & CStr(columnKey) & "."
        End If
        If StrComp( _
                CStr(localizedPair(1)), _
                TextCatalogWBS_TutorialText(CStr(columnKey), TEXT_LANGUAGE_EN), _
                vbBinaryCompare) <> 0 Then
            Err.Raise vbObjectError + 5583, _
                "WBSOnboardingHarness_ValidateTutorialCatalog", _
                "English tutorial mismatch for " & CStr(columnKey) & "."
        End If
        checkedCount = checkedCount + 1
    Next columnKey

    WBSOnboardingHarness_ValidateTutorialCatalog = _
        "PASS|tutorials=" & CStr(checkedCount) & "|cal=none"
    Exit Function

Failed:
    WBSOnboardingHarness_ValidateTutorialCatalog = _
        "ERROR|" & CStr(Err.Number) & "|" & Err.Source & "|" & Err.Description

End Function

' Renomme temporairement la colonne de nom de tâche pour capturer l'erreur du guide sur une copie de test. Tente ensuite de rétablir Task Name avant de rendre le diagnostic, sans garantir ce rétablissement si Excel le refuse.
Public Function WBSOnboardingHarness_CaptureMissingColumnDiagnostic() As String

    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim capturedDescription As String
    Dim renamedColumn As Boolean

    On Error GoTo HarnessError

    Set ws = ThisWorkbook.Worksheets("WBS")
    Set tbl = ws.ListObjects("tbl_WBS")

    SchemaListColumn(tbl, VTS_TABLE_WBS, VTS_COL_TASK_NAME).Name = "Task Name Missing"
    renamedColumn = True

    On Error Resume Next
    WBS_EnsureOnboardingGuide
    capturedDescription = Err.Description
    Err.Clear
    On Error GoTo HarnessError

SafeExit:
    On Error Resume Next
    If renamedColumn Then tbl.ListColumns("Task Name Missing").Name = "Task Name"
    On Error GoTo 0

    WBSOnboardingHarness_CaptureMissingColumnDiagnostic = capturedDescription
    Exit Function

HarnessError:
    capturedDescription = "HARNESS_ERROR: " & Err.Description
    Resume SafeExit

End Function
