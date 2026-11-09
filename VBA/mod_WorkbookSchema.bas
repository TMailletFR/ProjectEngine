Attribute VB_Name = "mod_WorkbookSchema"
Option Explicit

' Nom et mission : mod_WorkbookSchema contrôle les métadonnées de version et l'autorisation logique d'écriture du classeur.
' Responsabilité : lit et écrit les propriétés de schéma, marque une construction et bloque les opérations sur un schéma incompatible ou un import non disponible.
' Entrées : propriétés personnalisées des classeurs, version attendue, état d'import et indicateur de migration en cours.
' Sorties : version de schéma, autorisations, propriétés actualisées et avertissement ou erreur de blocage.
' Interactions : les commandes utilisateur et les contextes de planning utilisent ses gardes ; Migration fournit son état et les textes de refus.
' Limites : ne migre pas les données et ne vérifie pas les droits physiques du fichier ; l'autorisation repose ici sur la version et l'état logique d'import.


Public Const CURRENT_SCHEMA_VERSION As Long = 3
Public Const PE_SCHEMA_PROPERTY As String = "ProjectEngine.SchemaVersion"
Public Const PE_RELEASE_PROPERTY As String = "ProjectEngine.ReleaseId"


' Lit une propriété personnalisée par clé exacte et laisse la valeur Empty si elle n'existe pas.
Public Function WorkbookSchema_Property(ByVal wb As Workbook, ByVal key As String) As Variant
    Dim item As Object
    For Each item In wb.CustomDocumentProperties
        If StrComp(item.name, key, vbBinaryCompare) = 0 Then
            WorkbookSchema_Property = item.value
            Exit Function
        End If
    Next item
End Function


' Actualise une propriété existante ou la crée en nombre pour les entiers, en texte pour les autres valeurs.
Public Sub WorkbookSchema_SetProperty(ByVal wb As Workbook, ByVal key As String, ByVal value As Variant)
    Dim item As Object
    For Each item In wb.CustomDocumentProperties
        If StrComp(item.name, key, vbBinaryCompare) = 0 Then
            item.value = value
            Exit Sub
        End If
    Next item
    If VarType(value) = vbLong Or VarType(value) = vbInteger Then
        wb.CustomDocumentProperties.Add key, False, msoPropertyTypeNumber, value
    Else
        wb.CustomDocumentProperties.Add key, False, msoPropertyTypeString, CStr(value)
    End If
End Sub


' Retire la propriété personnalisée portant exactement la clé fournie, sans action si elle manque.
Public Sub WorkbookSchema_DeleteProperty(ByVal wb As Workbook, ByVal key As String)
    Dim item As Object
    For Each item In wb.CustomDocumentProperties
        If StrComp(item.name, key, vbBinaryCompare) = 0 Then
            item.Delete
            Exit Sub
        End If
    Next item
End Sub


' Lit la version de schéma et exige un entier positif représentable ; l'absence de propriété donne zéro.
Public Function WorkbookSchema_Version(ByVal wb As Workbook) As Long
    Dim value As Variant
    value = WorkbookSchema_Property(wb, PE_SCHEMA_PROPERTY)
    If IsEmpty(value) Then Exit Function
    If Not IsNumeric(value) Then Err.Raise 5, "WorkbookSchema", "INVALID_SCHEMA_METADATA"
    If CDbl(value) <> Fix(CDbl(value)) Or CDbl(value) < 1 Or CDbl(value) > 2147483647# Then
        Err.Raise 5, "WorkbookSchema", "INVALID_SCHEMA_METADATA"
    End If
    WorkbookSchema_Version = CLng(value)
End Function

' Only build/release tooling calls this; opening or importing never stamps a source.

' Marque ThisWorkbook avec la version de schéma courante et, si fourni, l'identifiant de livraison.
Public Sub WorkbookSchema_StampBuild(Optional ByVal releaseId As String = "")
    WorkbookSchema_SetProperty ThisWorkbook, PE_SCHEMA_PROPERTY, CURRENT_SCHEMA_VERSION
    If Len(Trim$(releaseId)) > 0 Then WorkbookSchema_SetProperty ThisWorkbook, PE_RELEASE_PROPERTY, releaseId
End Sub


' Autorise les écritures pour le schéma courant, sauf import échoué ou en cours hors migration active ; une erreur de lecture bloque également.
Public Function WorkbookSchema_WritesAllowed() As Boolean
    Dim state As String
    On Error GoTo Blocked
    If WorkbookSchema_Version(ThisWorkbook) <> CURRENT_SCHEMA_VERSION Then Exit Function
    state = CStr(WorkbookSchema_Property(ThisWorkbook, "ProjectEngine.ImportState"))
    If state = "FAILED" Or state = "IMPORT_IN_PROGRESS" Then
        If Not Migration_IsRunning() Then Exit Function
    End If
    WorkbookSchema_WritesAllowed = True
Blocked:
End Function


' Lève une erreur explicite lorsque l'état de schéma ou d'import interdit de poursuivre une opération d'écriture.
Public Sub WorkbookSchema_RequireWritable()
    If Not WorkbookSchema_WritesAllowed() Then
        Err.Raise vbObjectError + 5720, "WorkbookSchema", Migration_Text("MIGRATION.BLOCKED")
    End If
End Sub


' Vérifie la garde de schéma avant une commande utilisateur et affiche le motif de blocage si elle est refusée.
Public Function WorkbookSchema_UserActionAllowed() As Boolean
    WorkbookSchema_UserActionAllowed = WorkbookSchema_WritesAllowed()
    If Not WorkbookSchema_UserActionAllowed Then
        MsgBox Migration_Text("MIGRATION.BLOCKED"), vbExclamation, Migration_Text("MIGRATION.TITLE")
    End If
End Function


' Applique la même garde de schéma à l'initialisation d'ouverture et informe l'utilisateur en cas de refus.
Public Function WorkbookSchema_OpenAllowed() As Boolean
    WorkbookSchema_OpenAllowed = WorkbookSchema_WritesAllowed()
    If Not WorkbookSchema_OpenAllowed Then
        MsgBox Migration_Text("MIGRATION.BLOCKED"), vbExclamation, Migration_Text("MIGRATION.TITLE")
    End If
End Function


