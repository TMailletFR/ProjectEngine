Attribute VB_Name = "mod_VisibleTableHeaderLanguage"
Option Explicit

' Nom et mission : mod_VisibleTableHeaderLanguage matérialise les langues des véritables en-têtes des tables visibles.
' Responsabilité : reconnaître les colonnes par leur clé de schéma, renommer leurs titres avec contrôle et restauration, et retirer sur demande explicite les anciennes lignes de traduction.
' Entrées : domaine de langue, langue FR ou EN, définition du schéma et instantanés des titres physiques.
' Sorties : titres Excel traduits, correspondances de colonnes, états de langue physique et diagnostics de cohérence.
' Interactions : le schéma fournit clés et traductions ; les workflows de réglage pilotent le changement ; le service de contraintes identifie sa ligne d'aide à préserver.
' Limites : ne choisit pas les préférences de langue et ne calcule pas le planning ; la suppression de lignes héritées est un outil de migration explicite, absent des parcours ordinaires.


' Owns physical FR/EN ListObject header transactions for user-visible tables.
' It uses the visible-table schema as the only title catalogue.

Private Const VHL_ERROR_BASE As Long = vbObjectError + 5450
Private Const TMP_PREFIX As String = "__VTS_TMP_"


' Sauvegarde les titres, leur ordre physique et la langue détectée des tables rattachées au domaine demandé avant un changement de langue.
Public Function VisibleHeaders_CaptureOwnerSnapshot(ByVal ownerKey As String) As Object
    Set VisibleHeaders_CaptureOwnerSnapshot = VisibleHeaders_CaptureTablesSnapshot( _
        VisibleHeaders_TablesForOwner(ownerKey))
End Function


' Prend un instantané des en-têtes des cinq tables visibles gérées pour permettre leur restauration commune.
Public Function VisibleHeaders_CaptureAllSnapshot() As Object
    Set VisibleHeaders_CaptureAllSnapshot = VisibleHeaders_CaptureTablesSnapshot( _
        VisibleHeaders_AllTables())
End Function


' Vérifie les tables du domaine avant traduction : langue cible admise, feuilles modifiables et concordance de la langue physique avec l'état attendu.
Public Sub VisibleHeaders_PreflightOwner( _
    ByVal ownerKey As String, _
    ByVal targetLanguage As String)

    VisibleHeaders_PreflightTables VisibleHeaders_TablesForOwner(ownerKey), targetLanguage, True
End Sub


' Effectue les contrôles préalables de traduction sur toutes les tables visibles gérées avant toute écriture.
Public Sub VisibleHeaders_PreflightAll(ByVal targetLanguage As String)
    VisibleHeaders_PreflightTables VisibleHeaders_AllTables(), targetLanguage, True
End Sub


' Traduit les tables du domaine en utilisant l'ordre des clés capturé dans l'instantané pour ne pas attribuer un titre à la mauvaise colonne.
Public Sub VisibleHeaders_ApplyOwnerFromSnapshot( _
    ByVal snapshot As Object, _
    ByVal ownerKey As String, _
    ByVal targetLanguage As String)

    Dim tables As Variant
    tables = VisibleHeaders_TablesForOwner(ownerKey)
    VisibleHeaders_ApplyTablesFromSnapshot snapshot, tables, targetLanguage
End Sub


' Applique la langue cible aux cinq tables gérées depuis leur instantané commun.
Public Sub VisibleHeaders_ApplyAllFromSnapshot( _
    ByVal snapshot As Object, _
    ByVal targetLanguage As String)

    VisibleHeaders_ApplyTablesFromSnapshot snapshot, VisibleHeaders_AllTables(), targetLanguage
End Sub


' Rétablit les titres et langues physiques sauvegardés en passant par des noms temporaires pour éviter les collisions ; vérifie ensuite le résultat réel.
Public Sub VisibleHeaders_RestoreSnapshot(ByVal snapshot As Object)
    Dim tables As Variant
    Dim tableKey As Variant
    Dim tableSnapshot As Object
    Dim tableObject As ListObject
    Dim keys As Variant
    Dim i As Long
    Dim transactionId As String

    If snapshot Is Nothing Then Exit Sub
    tables = snapshot("Tables")
    transactionId = "RESTORE_" & Format$(Now, "yyyymmddhhnnss")

    On Error Resume Next
    For Each tableKey In tables
          Set tableSnapshot = Nothing
          Set tableObject = Nothing
        Set tableSnapshot = snapshot(CStr(tableKey))
        Set tableObject = VisibleHeaders_FindTable(CStr(tableKey))
        keys = tableSnapshot("ColumnKeys")
        For i = LBound(keys) To UBound(keys)
            tableObject.ListColumns(i + 1).Name = VisibleHeaders_TemporaryTitle( _
                CStr(tableKey), CStr(tableSnapshot("Key:" & CStr(i + 1))), transactionId)
        Next i
        For i = LBound(keys) To UBound(keys)
            If tableObject.ListColumns(i + 1).name <> CStr(tableSnapshot("Header:" & CStr(i + 1))) Then
                tableObject.ListColumns(i + 1).name = CStr(tableSnapshot("Header:" & CStr(i + 1)))
            End If
        Next i
        Schema_SetPhysicalHeaderLanguageOverride CStr(tableKey), CStr(tableSnapshot("PhysicalLanguage"))
    Next tableKey
    On Error GoTo 0
    VisibleHeaders_VerifySnapshot snapshot
End Sub


' Contrôle le nombre de colonnes, chaque titre et la langue détectée après restauration ; signale tout écart au lieu de supposer le retour arrière réussi.
Public Sub VisibleHeaders_VerifySnapshot(ByVal snapshot As Object)
    Dim tableKey As Variant, tbl As ListObject, saved As Object, keys As Variant, i As Long
    Dim arguments As Object
    If snapshot Is Nothing Then Exit Sub
    For Each tableKey In snapshot("Tables")
        Set saved = snapshot(CStr(tableKey))
        Set tbl = VisibleHeaders_FindTable(CStr(tableKey))
        keys = saved("ColumnKeys")
        If tbl.ListColumns.Count <> UBound(keys) - LBound(keys) + 1 Then
              Set arguments = TextCatalog_Arguments("Table", CStr(tableKey), "Actual", tbl.ListColumns.Count, "Expected", UBound(keys) - LBound(keys) + 1)
            Err.Raise VHL_ERROR_BASE + 16, "VisibleHeaders_VerifySnapshot", _
                PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.COLUMN_COUNT", _
                      arguments, arguments)
        End If
        For i = LBound(keys) To UBound(keys)
            If StrComp(tbl.ListColumns(i + 1).Name, CStr(saved("Header:" & CStr(i + 1))), vbBinaryCompare) <> 0 Then
                  Set arguments = TextCatalog_Arguments("Table", CStr(tableKey), "Column", i + 1, "Expected", CStr(saved("Header:" & CStr(i + 1))), "Actual", tbl.ListColumns(i + 1).Name)
                Err.Raise VHL_ERROR_BASE + 17, "VisibleHeaders_VerifySnapshot", _
                    PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.RESTORE_FAILED", _
                          arguments, arguments)
            End If
        Next i
        VisibleHeaders_ValidateTable CStr(tableKey), CStr(saved("PhysicalLanguage"))
    Next tableKey
End Sub


' Déduit la langue d'une table à partir de ses titres réels plutôt que du seul réglage de langue.
Public Function VisibleHeaders_CurrentTableLanguage(ByVal tableKey As String) As String
    Dim tableObject As ListObject
    Set tableObject = VisibleHeaders_FindTable(tableKey)
    VisibleHeaders_CurrentTableLanguage = VisibleHeaders_DetectTableLanguage(tableObject, tableKey)
End Function


' Exige que la langue reconnue dans les en-têtes corresponde à la langue demandée et fait remonter un diagnostic en cas d'écart.
Public Sub VisibleHeaders_ValidateTable( _
    ByVal tableKey As String, _
    ByVal expectedLanguage As String)

    Dim tableObject As ListObject
    Dim detectedLanguage As String

    Set tableObject = VisibleHeaders_FindTable(tableKey)
    detectedLanguage = VisibleHeaders_DetectTableLanguage(tableObject, tableKey)
    If detectedLanguage <> VisibleHeaders_NormalizeLanguage(expectedLanguage) Then
        Err.Raise VHL_ERROR_BASE + 1, "VisibleHeaders_ValidateTable", _
            PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.LANGUAGE_MISMATCH", _
                TextCatalog_Arguments("Table", tableKey, "Actual", detectedLanguage, "Expected", VisibleHeaders_NormalizeLanguage(expectedLanguage)), _
                TextCatalog_Arguments("Table", tableKey, "Actual", detectedLanguage, "Expected", VisibleHeaders_NormalizeLanguage(expectedLanguage)))
    End If
End Sub


' Produit une empreinte de contrôle fondée sur la longueur et la somme de contrôle des titres ordonnés, pour repérer un changement d'en-têtes.
Public Function VisibleHeaders_HeaderHash(ByVal tableKey As String) As String
    Dim tableObject As ListObject
    Dim i As Long
    Dim textValue As String

    Set tableObject = VisibleHeaders_FindTable(tableKey)
    For i = 1 To tableObject.ListColumns.count
        textValue = textValue & "|" & tableObject.ListColumns(i).name
    Next i
    VisibleHeaders_HeaderHash = CStr(Len(textValue)) & ":" & CStr(VisibleHeaders_TextChecksum(textValue))
End Function


' Renomme chaque table selon la langue physique attendue par le schéma, puis retire les dérogations temporaires de langue une fois l'ensemble terminé.
Public Sub VisibleHeaders_MaterializePersistedLanguages()
    Dim tables As Variant
    Dim tableKey As Variant
    Dim targetLanguage As String
    Dim snapshot As Object

    tables = VisibleHeaders_AllTables()
    For Each tableKey In tables
        targetLanguage = SchemaPhysicalHeaderLanguageForTable(CStr(tableKey))
        Set snapshot = VisibleHeaders_CaptureTablesSnapshot(Array(CStr(tableKey)))
        VisibleHeaders_ApplyTablesFromSnapshot snapshot, Array(CStr(tableKey)), targetLanguage
        Set snapshot = Nothing
    Next tableKey
    Schema_ClearPhysicalHeaderLanguageOverrides
End Sub


' Refuse les langues inconnues, les feuilles protégées et, si demandé, tout désaccord entre titres détectés et langue attendue avant la traduction.
Private Sub VisibleHeaders_PreflightTables( _
    ByVal tables As Variant, _
    ByVal targetLanguage As String, _
    ByVal requirePersistedMatch As Boolean)

    Dim tableKey As Variant
    Dim tableObject As ListObject
    Dim detectedLanguage As String
    Dim persistedLanguage As String

    Call VisibleHeaders_NormalizeLanguage(targetLanguage)
    For Each tableKey In tables
        Set tableObject = VisibleHeaders_FindTable(CStr(tableKey))
        If tableObject.parent.ProtectContents Then
            Err.Raise VHL_ERROR_BASE + 15, "VisibleHeaders_PreflightTables", _
                PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.PROTECTED_SHEET", _
                    TextCatalog_Arguments("Sheet", tableObject.parent.name, "Table", CStr(tableKey)), _
                    TextCatalog_Arguments("Sheet", tableObject.parent.name, "Table", CStr(tableKey)))
        End If
        detectedLanguage = VisibleHeaders_DetectTableLanguage(tableObject, CStr(tableKey))
        If requirePersistedMatch Then
            persistedLanguage = SchemaPhysicalHeaderLanguageForTable(CStr(tableKey))
            If detectedLanguage <> persistedLanguage Then
                Err.Raise VHL_ERROR_BASE + 2, "VisibleHeaders_PreflightTables", _
                    PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.PERSISTED_LANGUAGE_MISMATCH", _
                        TextCatalog_Arguments("Table", CStr(tableKey), "Persisted", persistedLanguage, "Actual", detectedLanguage), _
                        TextCatalog_Arguments("Table", CStr(tableKey), "Persisted", persistedLanguage, "Actual", detectedLanguage))
            End If
        End If
    Next tableKey
End Sub


' Renomme les colonnes en deux temps pour éviter les collisions de titres et contrôle la langue obtenue et l'absence de noms temporaires. Tente de restaurer l'instantané complet si une étape échoue.
Private Sub VisibleHeaders_ApplyTablesFromSnapshot( _
    ByVal snapshot As Object, _
    ByVal tables As Variant, _
    ByVal targetLanguage As String)

    Dim transactionId As String
    Dim tableKey As Variant
    Dim tableObject As ListObject
    Dim tableSnapshot As Object
    Dim keys As Variant
    Dim i As Long
    Dim normalizedLanguage As String
    Dim failureNumber As Long, failureDescription As String

    On Error GoTo Failed

    normalizedLanguage = VisibleHeaders_NormalizeLanguage(targetLanguage)
    If VisibleHeaders_SnapshotAlreadyInLanguage(snapshot, tables, normalizedLanguage) Then
        For Each tableKey In tables
            Schema_SetPhysicalHeaderLanguageOverride CStr(tableKey), normalizedLanguage
        Next tableKey
        Exit Sub
    End If

    transactionId = Format$(Now, "yyyymmddhhnnss") & "_" & CStr(Int(Rnd() * 1000000#))

    For Each tableKey In tables
        Set tableObject = VisibleHeaders_FindTable(CStr(tableKey))
        Set tableSnapshot = snapshot(CStr(tableKey))
        keys = tableSnapshot("ColumnKeys")
        For i = LBound(keys) To UBound(keys)
            tableObject.ListColumns(i + 1).name = VisibleHeaders_TemporaryTitle( _
                CStr(tableKey), CStr(tableSnapshot("Key:" & CStr(i + 1))), transactionId)
        Next i
    Next tableKey

    For Each tableKey In tables
        Set tableObject = VisibleHeaders_FindTable(CStr(tableKey))
        Set tableSnapshot = snapshot(CStr(tableKey))
        keys = tableSnapshot("ColumnKeys")
        For i = LBound(keys) To UBound(keys)
            tableObject.ListColumns(i + 1).name = SchemaColumnTitle( _
                CStr(tableKey), CStr(tableSnapshot("Key:" & CStr(i + 1))), normalizedLanguage)
        Next i
        Schema_SetPhysicalHeaderLanguageOverride CStr(tableKey), normalizedLanguage
        VisibleHeaders_ValidateTable CStr(tableKey), normalizedLanguage
    Next tableKey

    VisibleHeaders_AssertNoTemporaryResiduals
    Exit Sub

Failed:
    failureNumber = Err.Number
    failureDescription = Err.Description
    On Error Resume Next
    VisibleHeaders_RestoreSnapshot snapshot
    If Err.Number <> 0 Then failureDescription = failureDescription & vbCrLf & Err.Description
    On Error GoTo 0
    Err.Raise failureNumber, "VisibleHeaders_ApplyTablesFromSnapshot", failureDescription
End Sub


' Vérifie si l'instantané correspond déjà exactement aux titres et à la langue cibles pour éviter un renommage inutile.
Private Function VisibleHeaders_SnapshotAlreadyInLanguage( _
    ByVal snapshot As Object, _
    ByVal tables As Variant, _
    ByVal languageCode As String) As Boolean

    Dim tableKey As Variant
    Dim tableSnapshot As Object
    Dim keys As Variant
    Dim i As Long

    VisibleHeaders_SnapshotAlreadyInLanguage = True
    For Each tableKey In tables
        Set tableSnapshot = snapshot(CStr(tableKey))
        If CStr(tableSnapshot("PhysicalLanguage")) <> languageCode Then
            VisibleHeaders_SnapshotAlreadyInLanguage = False
            Exit Function
        End If
        keys = tableSnapshot("ColumnKeys")
        For i = LBound(keys) To UBound(keys)
            If CStr(tableSnapshot("Header:" & CStr(i + 1))) <> SchemaColumnTitle( _
                    CStr(tableKey), CStr(tableSnapshot("Key:" & CStr(i + 1))), languageCode) Then
                VisibleHeaders_SnapshotAlreadyInLanguage = False
                Exit Function
            End If
        Next i
    Next tableKey
End Function


' Enregistre pour chaque table la langue reconnue, les clés dans l'ordre physique et chaque titre exact ; refuse un nombre de colonnes incompatible avec le schéma.
Private Function VisibleHeaders_CaptureTablesSnapshot(ByVal tables As Variant) As Object
    Dim result As Object
    Dim tableSnapshot As Object
    Dim tableKey As Variant
    Dim tableObject As ListObject
    Dim keys As Variant
    Dim physicalKeys As Variant
    Dim i As Long

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbBinaryCompare
    result.Add "Tables", tables

    For Each tableKey In tables
        Set tableObject = VisibleHeaders_FindTable(CStr(tableKey))
        keys = SchemaColumnKeys(CStr(tableKey))
        If tableObject.ListColumns.count <> UBound(keys) - LBound(keys) + 1 Then
            Err.Raise VHL_ERROR_BASE + 3, "VisibleHeaders_CaptureTablesSnapshot", _
                PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.COLUMN_COUNT", _
                    TextCatalog_Arguments("Table", CStr(tableKey), "Actual", CStr(tableObject.ListColumns.count), "Expected", CStr(UBound(keys) - LBound(keys) + 1)), _
                    TextCatalog_Arguments("Table", CStr(tableKey), "Actual", CStr(tableObject.ListColumns.count), "Expected", CStr(UBound(keys) - LBound(keys) + 1)))
        End If

        Set tableSnapshot = CreateObject("Scripting.Dictionary")
        tableSnapshot.CompareMode = vbBinaryCompare
        tableSnapshot.Add "PhysicalLanguage", VisibleHeaders_DetectTableLanguage(tableObject, CStr(tableKey))
        physicalKeys = VisibleHeaders_PhysicalColumnKeys(tableObject, CStr(tableKey), CStr(tableSnapshot("PhysicalLanguage")))
        tableSnapshot.Add "ColumnKeys", physicalKeys
        For i = LBound(keys) To UBound(keys)
            tableSnapshot.Add "Key:" & CStr(i + 1), CStr(physicalKeys(i))
            tableSnapshot.Add "Header:" & CStr(i + 1), tableObject.ListColumns(i + 1).name
        Next i
        result.Add CStr(tableKey), tableSnapshot
    Next tableKey

    Set VisibleHeaders_CaptureTablesSnapshot = result
End Function


' Reconnaît les titres français ou anglais, exige une clé unique par colonne et rejette les mélanges de langues. Les titres identiques dans les deux langues ne tranchent pas le choix ; quelques corruptions d'encodage connues sont tolérées pour la reconnaissance.
Private Function VisibleHeaders_DetectTableLanguage( _
    ByVal tableObject As ListObject, _
    ByVal tableKey As String) As String

    Dim keys As Variant
    Dim i As Long
    Dim enTitle As String
    Dim frTitle As String
    Dim physicalTitle As String
    Dim recoveredTitle As String
    Dim detectedLanguage As String
    Dim seenTitles As Object
    Dim seenKeys As Object
    Dim matchedKey As String
    Dim matchedLanguage As String

    keys = SchemaColumnKeys(tableKey)
    If tableObject.ListColumns.count <> UBound(keys) - LBound(keys) + 1 Then
        Err.Raise VHL_ERROR_BASE + 4, "VisibleHeaders_DetectTableLanguage", _
            PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.COLUMN_COUNT", _
                TextCatalog_Arguments("Table", tableKey, "Actual", CStr(tableObject.ListColumns.count), "Expected", CStr(UBound(keys) - LBound(keys) + 1)), _
                TextCatalog_Arguments("Table", tableKey, "Actual", CStr(tableObject.ListColumns.count), "Expected", CStr(UBound(keys) - LBound(keys) + 1)))
    End If

    Set seenTitles = CreateObject("Scripting.Dictionary")
    seenTitles.CompareMode = vbBinaryCompare
    Set seenKeys = CreateObject("Scripting.Dictionary")
    seenKeys.CompareMode = vbBinaryCompare

    For i = LBound(keys) To UBound(keys)
        physicalTitle = tableObject.ListColumns(i + 1).name
        If seenTitles.exists(physicalTitle) Then
            Err.Raise VHL_ERROR_BASE + 5, "VisibleHeaders_DetectTableLanguage", _
                PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.DUPLICATE_PHYSICAL_HEADER", _
                    TextCatalog_Arguments("Header", physicalTitle, "Table", tableKey), _
                    TextCatalog_Arguments("Header", physicalTitle, "Table", tableKey))
        End If
        seenTitles.Add physicalTitle, True

        matchedKey = VisibleHeaders_MatchColumnKey(tableKey, physicalTitle, matchedLanguage)
        If Len(matchedKey) = 0 Then
            recoveredTitle = VisibleHeaders_RecoverImportedMojibake(physicalTitle)
            If StrComp(recoveredTitle, physicalTitle, vbBinaryCompare) <> 0 Then
                matchedKey = VisibleHeaders_MatchColumnKey(tableKey, recoveredTitle, matchedLanguage)
            End If
        End If
        If Len(matchedKey) = 0 Then
            enTitle = VisibleHeaders_ExpectedTitleList(tableKey, VTS_LANG_EN)
            frTitle = VisibleHeaders_ExpectedTitleList(tableKey, VTS_LANG_FR)
            Err.Raise VHL_ERROR_BASE + 6, "VisibleHeaders_DetectTableLanguage", _
                PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.UNKNOWN_PHYSICAL_HEADER", _
                    TextCatalog_Arguments("Table", tableKey, "Column", CStr(i + 1), "Observed", physicalTitle, "English", enTitle, "French", frTitle), _
                    TextCatalog_Arguments("Table", tableKey, "Column", CStr(i + 1), "Observed", physicalTitle, "English", enTitle, "French", frTitle))
        End If
        If seenKeys.exists(matchedKey) Then
            Err.Raise VHL_ERROR_BASE + 12, "VisibleHeaders_DetectTableLanguage", _
                PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.DUPLICATE_SCHEMA_KEY", _
                    TextCatalog_Arguments("Key", matchedKey, "Table", tableKey), _
                    TextCatalog_Arguments("Key", matchedKey, "Table", tableKey))
        End If
        seenKeys.Add matchedKey, True

        If matchedLanguage = "BOTH" Then
            ' Neutral headers such as ID, WBS or Date do not decide table language.
        ElseIf matchedLanguage = VTS_LANG_EN Then
            If detectedLanguage = "" Then detectedLanguage = VTS_LANG_EN
            If detectedLanguage <> VTS_LANG_EN Then GoTo MixedState
        ElseIf matchedLanguage = VTS_LANG_FR Then
            If detectedLanguage = "" Then detectedLanguage = VTS_LANG_FR
            If detectedLanguage <> VTS_LANG_FR Then GoTo MixedState
        End If
    Next i

    For i = LBound(keys) To UBound(keys)
        If Not seenKeys.exists(CStr(keys(i))) Then
            Err.Raise VHL_ERROR_BASE + 13, "VisibleHeaders_DetectTableLanguage", _
                PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.MISSING_SCHEMA_KEY", _
                    TextCatalog_Arguments("Key", CStr(keys(i)), "Table", tableKey), _
                    TextCatalog_Arguments("Key", CStr(keys(i)), "Table", tableKey))
        End If
    Next i

    If detectedLanguage = "" Then detectedLanguage = SchemaPhysicalHeaderLanguageForTable(tableKey)
    VisibleHeaders_DetectTableLanguage = detectedLanguage
    Exit Function

MixedState:
    Err.Raise VHL_ERROR_BASE + 7, "VisibleHeaders_DetectTableLanguage", _
        PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.MIXED_LANGUAGE", _
            TextCatalog_Arguments("Table", tableKey), TextCatalog_Arguments("Table", tableKey))
End Function


' Associe chaque colonne physique à sa clé stable de schéma dans la langue reconnue, sans supposer que les colonnes sont dans l'ordre canonique.
Private Function VisibleHeaders_PhysicalColumnKeys( _
    ByVal tableObject As ListObject, _
    ByVal tableKey As String, _
    ByVal languageCode As String) As Variant

    Dim keys As Variant
    Dim physicalKeys() As String
    Dim i As Long
    Dim matchedLanguage As String
    Dim physicalTitle As String
    Dim recoveredTitle As String

    keys = SchemaColumnKeys(tableKey)
    ReDim physicalKeys(LBound(keys) To UBound(keys))
    For i = LBound(keys) To UBound(keys)
        physicalTitle = tableObject.ListColumns(i + 1).name
        physicalKeys(i) = VisibleHeaders_MatchColumnKey( _
            tableKey, physicalTitle, matchedLanguage)
        If Len(physicalKeys(i)) = 0 Then
            recoveredTitle = VisibleHeaders_RecoverImportedMojibake(physicalTitle)
            If StrComp(recoveredTitle, physicalTitle, vbBinaryCompare) <> 0 Then
                physicalKeys(i) = VisibleHeaders_MatchColumnKey( _
                    tableKey, recoveredTitle, matchedLanguage)
            End If
        End If
        If (matchedLanguage <> languageCode And matchedLanguage <> "BOTH") Or Len(physicalKeys(i)) = 0 Then
            Err.Raise VHL_ERROR_BASE + 14, "VisibleHeaders_PhysicalColumnKeys", _
                PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.UNMAPPED_HEADER", _
                    TextCatalog_Arguments("Header", physicalTitle, "Table", tableKey, "Language", languageCode), _
                    TextCatalog_Arguments("Header", physicalTitle, "Table", tableKey, "Language", languageCode))
        End If
    Next i
    VisibleHeaders_PhysicalColumnKeys = physicalKeys
End Function


' Reconstitue certains accents et signes français connus après une mauvaise interprétation UTF-8 lors d'un import, uniquement dans le texte retourné.
Private Function VisibleHeaders_RecoverImportedMojibake(ByVal textValue As String) As String
    textValue = Replace(textValue, ChrW$(&HC3) & ChrW$(&HA9), "é")
    textValue = Replace(textValue, ChrW$(&HC3) & ChrW$(&HA8), "è")
    textValue = Replace(textValue, ChrW$(&HC3) & ChrW$(&HAA), "ê")
    textValue = Replace(textValue, ChrW$(&HC3) & ChrW$(&HAB), "ë")
    textValue = Replace(textValue, ChrW$(&HC3) & ChrW$(&HA0), "à")
    textValue = Replace(textValue, ChrW$(&HC3) & ChrW$(&HA2), "â")
    textValue = Replace(textValue, ChrW$(&HC3) & ChrW$(&HB9), "ù")
    textValue = Replace(textValue, ChrW$(&HC3) & ChrW$(&HBB), "û")
    textValue = Replace(textValue, ChrW$(&HC3) & ChrW$(&HB4), "ô")
    textValue = Replace(textValue, ChrW$(&HC3) & ChrW$(&HAE), "î")
    textValue = Replace(textValue, ChrW$(&HC3) & ChrW$(&HAF), "ï")
    textValue = Replace(textValue, ChrW$(&HC3) & ChrW$(&HA7), "ç")
    textValue = Replace(textValue, ChrW$(&HC3) & ChrW$(&H2030), "É")
    textValue = Replace(textValue, ChrW$(&HC3) & ChrW$(&H2C6), "È")
    textValue = Replace(textValue, ChrW$(&HC3) & ChrW$(&H160), "Ê")
    textValue = Replace(textValue, ChrW$(&HC3) & ChrW$(&H2039), "Ë")
    textValue = Replace(textValue, ChrW$(&HC3) & ChrW$(&H20AC), "À")
    textValue = Replace(textValue, ChrW$(&HC3) & ChrW$(&H2021), "Ç")
    textValue = Replace(textValue, ChrW$(&HE2) & ChrW$(&H20AC) & ChrW$(&H2122), "'")
    textValue = Replace(textValue, ChrW$(&HE2) & ChrW$(&H20AC) & ChrW$(&H201C), "-")
    textValue = Replace(textValue, ChrW$(&HE2) & ChrW$(&H20AC) & ChrW$(&H201D), "-")
    textValue = Replace(textValue, ChrW$(&HC2), vbNullString)
    VisibleHeaders_RecoverImportedMojibake = textValue
End Function


' Recherche une correspondance exacte entre un titre et les traductions du schéma, en précisant s'il appartient au français, à l'anglais ou aux deux.
Private Function VisibleHeaders_MatchColumnKey( _
    ByVal tableKey As String, _
    ByVal physicalTitle As String, _
    ByRef matchedLanguage As String) As String

    Dim keys As Variant
    Dim key As Variant

    keys = SchemaColumnKeys(tableKey)
    For Each key In keys
        If StrComp(SchemaColumnTitle(tableKey, CStr(key), VTS_LANG_EN), _
                   SchemaColumnTitle(tableKey, CStr(key), VTS_LANG_FR), vbBinaryCompare) = 0 And _
           StrComp(physicalTitle, SchemaColumnTitle(tableKey, CStr(key), VTS_LANG_EN), vbBinaryCompare) = 0 Then
            matchedLanguage = "BOTH"
            VisibleHeaders_MatchColumnKey = CStr(key)
            Exit Function
        End If
        If StrComp(physicalTitle, SchemaColumnTitle(tableKey, CStr(key), VTS_LANG_EN), vbBinaryCompare) = 0 Then
            matchedLanguage = VTS_LANG_EN
            VisibleHeaders_MatchColumnKey = CStr(key)
            Exit Function
        End If
        If StrComp(physicalTitle, SchemaColumnTitle(tableKey, CStr(key), VTS_LANG_FR), vbBinaryCompare) = 0 Then
            matchedLanguage = VTS_LANG_FR
            VisibleHeaders_MatchColumnKey = CStr(key)
            Exit Function
        End If
    Next key
    matchedLanguage = ""
End Function


' Énumère les titres acceptés d'une table dans une langue pour rendre le diagnostic d'en-tête inconnu exploitable.
Private Function VisibleHeaders_ExpectedTitleList( _
    ByVal tableKey As String, _
    ByVal languageCode As String) As String

    Dim keys As Variant
    Dim key As Variant
    Dim result As String

    keys = SchemaColumnKeys(tableKey)
    For Each key In keys
        If Len(result) > 0 Then result = result & " / "
        result = result & SchemaColumnTitle(tableKey, CStr(key), languageCode)
    Next key
    VisibleHeaders_ExpectedTitleList = result
End Function


' Retrouve une table par son nom exact dans le classeur porteur et signale explicitement son absence.
Private Function VisibleHeaders_FindTable(ByVal tableKey As String) As ListObject
    Dim worksheetObject As Worksheet
    Dim tableObject As ListObject

    For Each worksheetObject In ThisWorkbook.Worksheets
        For Each tableObject In worksheetObject.ListObjects
            If StrComp(tableObject.name, tableKey, vbBinaryCompare) = 0 Then
                Set VisibleHeaders_FindTable = tableObject
                Exit Function
            End If
        Next tableObject
    Next worksheetObject

    Err.Raise VHL_ERROR_BASE + 8, "VisibleHeaders_FindTable", _
        PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.TABLE_NOT_FOUND", _
            TextCatalog_Arguments("Table", tableKey), TextCatalog_Arguments("Table", tableKey))
End Function


' Délimite les tables visibles affectées par chaque domaine de langue ; Dashboard, Gantt et Finance n'ont pas de table à renommer ici.
Private Function VisibleHeaders_TablesForOwner(ByVal ownerKey As String) As Variant
    Select Case UCase$(Trim$(ownerKey))
        Case "WBS"
            VisibleHeaders_TablesForOwner = Array(VTS_TABLE_WBS)
        Case "SCURVE", "S-CURVE"
            VisibleHeaders_TablesForOwner = Array(VTS_TABLE_SCURVE)
        Case "CONSTRAINTS"
            VisibleHeaders_TablesForOwner = Array(VTS_TABLE_CONSTRAINTS)
        Case "EVENT", "EVENT_HISTORY"
            VisibleHeaders_TablesForOwner = Array(VTS_TABLE_EVENT_HISTORY, VTS_TABLE_EVENT_ACK)
        Case "DASHBOARD", "GANTT", "FINANCE"
            VisibleHeaders_TablesForOwner = Array()
        Case Else
            Err.Raise VHL_ERROR_BASE + 9, "VisibleHeaders_TablesForOwner", _
                PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.UNKNOWN_OWNER", _
                    TextCatalog_Arguments("Owner", ownerKey), TextCatalog_Arguments("Owner", ownerKey))
    End Select
End Function


' Fixe le périmètre des cinq tables dont les en-têtes physiques sont gérés : WBS, S-Curve, contraintes, historique et acquittements.
Private Function VisibleHeaders_AllTables() As Variant
    VisibleHeaders_AllTables = Array( _
        VTS_TABLE_WBS, VTS_TABLE_SCURVE, VTS_TABLE_CONSTRAINTS, _
        VTS_TABLE_EVENT_HISTORY, VTS_TABLE_EVENT_ACK)
End Function


' Accepte uniquement FR ou EN après nettoyage de la saisie ; refuse les autres codes au lieu de choisir une langue de secours.
Private Function VisibleHeaders_NormalizeLanguage(ByVal languageCode As String) As String
    Select Case UCase$(Trim$(languageCode))
        Case VTS_LANG_FR
            VisibleHeaders_NormalizeLanguage = VTS_LANG_FR
        Case VTS_LANG_EN
            VisibleHeaders_NormalizeLanguage = VTS_LANG_EN
        Case Else
            Err.Raise VHL_ERROR_BASE + 10, "VisibleHeaders_NormalizeLanguage", _
                PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.UNSUPPORTED_LANGUAGE", _
                    TextCatalog_Arguments("Language", languageCode), TextCatalog_Arguments("Language", languageCode))
    End Select
End Function


' Fabrique un titre intermédiaire par table, colonne et opération pour éviter les collisions pendant un renommage ou une restauration.
Private Function VisibleHeaders_TemporaryTitle( _
    ByVal tableKey As String, _
    ByVal columnKey As String, _
    ByVal transactionId As String) As String

    VisibleHeaders_TemporaryTitle = TMP_PREFIX & Replace(tableKey, "tbl_", "") & "_" & _
        columnKey & "_" & transactionId
End Function


' Parcourt les en-têtes des tables visibles et échoue si un nom temporaire subsiste après l'application d'une langue.
Private Sub VisibleHeaders_AssertNoTemporaryResiduals()
    Dim worksheetObject As Worksheet
    Dim tableObject As ListObject
    Dim columnObject As listColumn

    For Each worksheetObject In ThisWorkbook.Worksheets
        For Each tableObject In worksheetObject.ListObjects
            If SchemaIsVisibleTable(tableObject.name) Then
                For Each columnObject In tableObject.ListColumns
                    If left$(columnObject.name, Len(TMP_PREFIX)) = TMP_PREFIX Then
                        Err.Raise VHL_ERROR_BASE + 11, "VisibleHeaders_AssertNoTemporaryResiduals", _
                            PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.TEMPORARY_RESIDUAL", _
                                TextCatalog_Arguments("Header", columnObject.name, "Table", tableObject.name), _
                                TextCatalog_Arguments("Header", columnObject.name, "Table", tableObject.name))
                    End If
                Next columnObject
            End If
        Next tableObject
    Next worksheetObject
End Sub


' Distingue visuellement les colonnes automatiques en grisant leurs en-têtes et données. Dans WBS, préserve les fonds des colonnes de saisie qui appartiennent à l'utilisateur.
Public Sub VisibleHeaders_ApplyReadOnlyStyle(ByVal tbl As ListObject, ByVal automaticColumns As Range)
    Dim headers As Range, body As Range
    ' WBS input formatting belongs to the PM; only the headers and outputs are projected.
    If tbl.name = VTS_TABLE_WBS Then
        tbl.HeaderRowRange.Interior.Pattern = xlNone
    Else
        tbl.Range.Interior.Pattern = xlNone
    End If
    tbl.HeaderRowRange.font.color = vbWhite
    If automaticColumns Is Nothing Then Exit Sub
    Set headers = Application.Intersect(tbl.HeaderRowRange, automaticColumns)
    If Not headers Is Nothing Then
        headers.Interior.color = RGB(208, 208, 208)
        headers.font.color = vbBlack
    End If
    If Not tbl.DataBodyRange Is Nothing Then
        Set body = Application.Intersect(tbl.DataBodyRange, automaticColumns)
        If Not body Is Nothing Then body.Interior.color = RGB(232, 232, 232)
    End If
End Sub


' Outil de migration explicite : contrôle toutes les feuilles avant de supprimer leurs anciennes lignes de titres traduits, en préservant la ligne d'aide des contraintes. N'est pas destiné à être appelé par l'ouverture, la remise à zéro, Update ou un changement de langue.
Public Sub VisibleHeaders_MigrateLegacyLocalizedTitleRows()
    Dim oldEvents As Boolean
    Dim oldScreenUpdating As Boolean
    Dim oldCalculation As XlCalculation
    Dim errorNumber As Long
    Dim errorSource As String
    Dim errorDescription As String

    oldEvents = Application.EnableEvents
    oldScreenUpdating = Application.ScreenUpdating
    oldCalculation = Application.Calculation
    On Error GoTo Failed

    ' Preflight every sheet before the first destructive edit. This routine is
    ' intentionally not called by Open, Reset, Update or language workflows.
    VisibleHeaders_PreflightLegacyRow "WBS", VTS_TABLE_WBS, 4, 5, 4
    VisibleHeaders_PreflightLegacyRow "SCURVE", VTS_TABLE_SCURVE, 1, 2, 1
    VisibleHeaders_PreflightLegacyRow "CONSTRAINTS", VTS_TABLE_CONSTRAINTS, 1, 2, 1
    VisibleHeaders_PreflightLegacyRow "EVENT_HISTORY", VTS_TABLE_EVENT_HISTORY, 3, 4, 3
    VisibleHeaders_PreflightLegacyRow "EVENT_ACK", VTS_TABLE_EVENT_ACK, 2, 3, 2

    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    VisibleHeaders_DeleteLegacyRowIfPresent "WBS", VTS_TABLE_WBS, 4, 5, 4
    VisibleHeaders_DeleteLegacyRowIfPresent "SCURVE", VTS_TABLE_SCURVE, 1, 2, 1
    VisibleHeaders_DeleteLegacyRowIfPresent "CONSTRAINTS", VTS_TABLE_CONSTRAINTS, 1, 2, 1
    VisibleHeaders_DeleteLegacyRowIfPresent "EVENT_HISTORY", VTS_TABLE_EVENT_HISTORY, 3, 4, 3
    VisibleHeaders_DeleteLegacyRowIfPresent "EVENT_ACK", VTS_TABLE_EVENT_ACK, 2, 3, 2

CleanExit:
    Application.Calculation = oldCalculation
    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEvents
    Exit Sub

Failed:
    errorNumber = Err.number
    errorSource = Err.source
    errorDescription = Err.description
    On Error Resume Next
    Application.Calculation = oldCalculation
    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEvents
    On Error GoTo 0
    Err.Raise errorNumber, errorSource, errorDescription
End Sub


' Avant suppression d'une ancienne ligne de traduction, exige la position attendue, des titres connus, aucune fusion, aucune donnée latérale et aucune forme traversant cette ligne.
Private Sub VisibleHeaders_PreflightLegacyRow( _
    ByVal worksheetName As String, _
    ByVal tableKey As String, _
    ByVal legacyRow As Long, _
    ByVal legacyHeaderRow As Long, _
    ByVal migratedHeaderRow As Long)

    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim candidate As Range
    Dim usedLastColumn As Long
    Dim i As Long
    Dim shapeObject As shape
    Dim cellText As String
    Dim keys As Variant

    Set ws = ThisWorkbook.Worksheets(worksheetName)
    Set tbl = ws.ListObjects(tableKey)

    If tableKey = VTS_TABLE_CONSTRAINTS Then
        If Constraints_HasHelpRow(tbl) Then Exit Sub
    End If
    If tbl.HeaderRowRange.row = migratedHeaderRow Then Exit Sub
    If tbl.HeaderRowRange.row <> legacyHeaderRow Then
        Err.Raise VHL_ERROR_BASE + 20, "VisibleHeaders_PreflightLegacyRow", _
            PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.UNEXPECTED_HEADER_ROW", _
                TextCatalog_Arguments("Table", tableKey, "Actual", CStr(tbl.HeaderRowRange.row), "Legacy", CStr(legacyHeaderRow), "Migrated", CStr(migratedHeaderRow)), _
                TextCatalog_Arguments("Table", tableKey, "Actual", CStr(tbl.HeaderRowRange.row), "Legacy", CStr(legacyHeaderRow), "Migrated", CStr(migratedHeaderRow)))
    End If
    If legacyRow <> tbl.HeaderRowRange.row - 1 Then
        Err.Raise VHL_ERROR_BASE + 21, "VisibleHeaders_PreflightLegacyRow", _
            PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.LEGACY_ROW_POSITION", _
                TextCatalog_Arguments("Table", tableKey), TextCatalog_Arguments("Table", tableKey))
    End If
    keys = SchemaColumnKeys(tableKey)
    If tbl.ListColumns.count <> UBound(keys) - LBound(keys) + 1 Then
        Err.Raise VHL_ERROR_BASE + 22, "VisibleHeaders_PreflightLegacyRow", _
            PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.LEGACY_COLUMN_COUNT", _
                TextCatalog_Arguments("Table", tableKey), TextCatalog_Arguments("Table", tableKey))
    End If

    Set candidate = ws.cells(legacyRow, tbl.Range.column).Resize(1, tbl.ListColumns.count)
    If CBool(candidate.MergeCells) Then
        Err.Raise VHL_ERROR_BASE + 23, "VisibleHeaders_PreflightLegacyRow", _
            PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.LEGACY_MERGED_CELLS", _
                TextCatalog_Arguments("Table", tableKey), TextCatalog_Arguments("Table", tableKey))
    End If
    If Application.WorksheetFunction.CountA(candidate) <> tbl.ListColumns.count Then
        Err.Raise VHL_ERROR_BASE + 24, "VisibleHeaders_PreflightLegacyRow", _
            PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.LEGACY_LABEL_COUNT", _
                TextCatalog_Arguments("Table", tableKey), TextCatalog_Arguments("Table", tableKey))
    End If

    usedLastColumn = ws.UsedRange.column + ws.UsedRange.columns.count - 1
    If tbl.Range.column > 1 Then
        If Application.WorksheetFunction.CountA( _
                ws.cells(legacyRow, 1).Resize(1, tbl.Range.column - 1)) > 0 Then
            Err.Raise VHL_ERROR_BASE + 25, "VisibleHeaders_PreflightLegacyRow", _
                PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.LEGACY_OUTSIDE_DATA", _
                    TextCatalog_Arguments("Position", TextCatalog_Get("COMMON.POSITION.BEFORE", TEXT_LANGUAGE_EN), "Sheet", worksheetName), _
                    TextCatalog_Arguments("Position", TextCatalog_Get("COMMON.POSITION.BEFORE", TEXT_LANGUAGE_FR), "Sheet", worksheetName))
        End If
    End If
    If usedLastColumn > tbl.Range.column + tbl.ListColumns.count - 1 Then
        If Application.WorksheetFunction.CountA(ws.cells(legacyRow, _
                tbl.Range.column + tbl.ListColumns.count).Resize(1, _
                usedLastColumn - tbl.Range.column - tbl.ListColumns.count + 1)) > 0 Then
            Err.Raise VHL_ERROR_BASE + 26, "VisibleHeaders_PreflightLegacyRow", _
                PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.LEGACY_OUTSIDE_DATA", _
                    TextCatalog_Arguments("Position", TextCatalog_Get("COMMON.POSITION.AFTER", TEXT_LANGUAGE_EN), "Sheet", worksheetName), _
                    TextCatalog_Arguments("Position", TextCatalog_Get("COMMON.POSITION.AFTER", TEXT_LANGUAGE_FR), "Sheet", worksheetName))
        End If
    End If

    For i = 1 To tbl.ListColumns.count
        cellText = Trim$(CStr(candidate.cells(1, i).Value2))
        If Not VisibleHeaders_IsKnownLocalizedTitle(tableKey, cellText) Then
            Err.Raise VHL_ERROR_BASE + 27, "VisibleHeaders_PreflightLegacyRow", _
                PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.LEGACY_UNKNOWN_CONTENT", _
                    TextCatalog_Arguments("Content", cellText, "Table", tableKey, "Column", CStr(i)), _
                    TextCatalog_Arguments("Content", cellText, "Table", tableKey, "Column", CStr(i)))
        End If
    Next i

    For Each shapeObject In ws.Shapes
        If shapeObject.TopLeftCell.row <= legacyRow And _
           shapeObject.BottomRightCell.row >= legacyRow Then
            Err.Raise VHL_ERROR_BASE + 28, "VisibleHeaders_PreflightLegacyRow", _
                PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.LEGACY_SHAPE_INTERSECTION", _
                    TextCatalog_Arguments("Shape", shapeObject.name, "Sheet", worksheetName), _
                    TextCatalog_Arguments("Shape", shapeObject.name, "Sheet", worksheetName))
        End If
    Next shapeObject
End Sub


' Supprime la ligne héritée seulement si la table n'est pas déjà déplacée, puis contrôle position, dimensions et titres de la table ; laisse intacte la ligne d'aide des contraintes.
Private Sub VisibleHeaders_DeleteLegacyRowIfPresent( _
    ByVal worksheetName As String, _
    ByVal tableKey As String, _
    ByVal legacyRow As Long, _
    ByVal legacyHeaderRow As Long, _
    ByVal migratedHeaderRow As Long)

    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim columnCount As Long
    Dim rowCount As Long
    Dim headerText As String

    Set ws = ThisWorkbook.Worksheets(worksheetName)
    Set tbl = ws.ListObjects(tableKey)
    If tableKey = VTS_TABLE_CONSTRAINTS Then
        If Constraints_HasHelpRow(tbl) Then Exit Sub
    End If
    If tbl.HeaderRowRange.row = migratedHeaderRow Then Exit Sub

    columnCount = tbl.ListColumns.count
    rowCount = tbl.ListRows.count
    headerText = VisibleHeaders_HeaderText(tbl)
    ws.rows(legacyRow).Delete Shift:=xlUp

    Set tbl = ws.ListObjects(tableKey)
    If tbl.HeaderRowRange.row <> migratedHeaderRow Or _
       tbl.ListColumns.count <> columnCount Or _
       tbl.ListRows.count <> rowCount Or _
       VisibleHeaders_HeaderText(tbl) <> headerText Then
        Err.Raise VHL_ERROR_BASE + 29, "VisibleHeaders_DeleteLegacyRowIfPresent", _
            PlanningMessageText_Format("VISIBLE_HEADERS.ERROR.POST_DELETE_VALIDATION", _
                TextCatalog_Arguments("Table", tableKey), TextCatalog_Arguments("Table", tableKey))
    End If
End Sub


' Concatène les titres dans leur ordre physique avec un séparateur pour comparer les en-têtes avant et après une suppression de ligne.
Private Function VisibleHeaders_HeaderText(ByVal tableObject As ListObject) As String
    Dim i As Long

    For i = 1 To tableObject.ListColumns.count
        VisibleHeaders_HeaderText = VisibleHeaders_HeaderText & ChrW$(30) & _
            tableObject.ListColumns(i).name
    Next i
End Function


' Vérifie qu'un texte correspond exactement à l'un des titres français ou anglais autorisés pour la table avant d'admettre sa suppression comme ancienne traduction.
Private Function VisibleHeaders_IsKnownLocalizedTitle( _
    ByVal tableKey As String, _
    ByVal candidateTitle As String) As Boolean

    Dim keys As Variant
    Dim key As Variant

    keys = SchemaColumnKeys(tableKey)
    For Each key In keys
        If StrComp(candidateTitle, SchemaColumnTitle(tableKey, CStr(key), VTS_LANG_FR), _
                vbBinaryCompare) = 0 Or _
           StrComp(candidateTitle, SchemaColumnTitle(tableKey, CStr(key), VTS_LANG_EN), _
                vbBinaryCompare) = 0 Then
            VisibleHeaders_IsKnownLocalizedTitle = True
            Exit Function
        End If
    Next key
End Function


' Calcule la somme de contrôle utilisée pour détecter les variations de texte des en-têtes, sans prétendre fournir une empreinte cryptographique.
Private Function VisibleHeaders_TextChecksum(ByVal textValue As String) As Long
    Dim i As Long
    Dim checksum As Long

    For i = 1 To Len(textValue)
        checksum = ((checksum * 33) Xor AscW(Mid$(textValue, i, 1))) And &H7FFFFFFF
    Next i
    VisibleHeaders_TextChecksum = checksum
End Function


