Attribute VB_Name = "mod_TextCatalog"
Option Explicit

' Nom et mission : mod_TextCatalog fournit le catalogue commun de textes français et anglais de ProjectEngine.
' Responsabilité : assemble les définitions des domaines, recherche les traductions, remplace les paramètres nommés et conserve les diagnostics du catalogue en session.
' Entrées : clés de messages, langue explicitement demandée, couples nom/valeur et définitions fournies par les modules de textes.
' Sorties : texte traduit ou marqueur de manque, inventaires de validation et compteurs de construction et de consultation.
' Interactions : appelle les fournisseurs TextCatalog de chaque domaine et VisibleTableSchema pour les en-têtes ; les messages de démarrage du catalogue évitent une construction récursive.
' Limites : ne choisit pas la langue métier d'un domaine et ne dessine aucune interface ; le recours à l'anglais est diagnostiqué et ne remplace pas la validation des traductions.


'===============================================================================
' DOMAINE / DOMAIN : Localization foundation
'
' Resolves symbolic text keys without owning language selection. Domain owners
' pass an explicit language key. The runtime registry is built once per session
' and performs no Excel object-model access during lookup or formatting.
'===============================================================================

Public Const TEXT_LANGUAGE_EN As String = "EN"
Public Const TEXT_LANGUAGE_FR As String = "FR"

Private Const MISSING_TEXT_PREFIX As String = "[missing text:"

Private mTextsByKey As Object
Private mDiagnostics As Collection
Private mCatalogBuilt As Boolean
Private mCatalogBuilding As Boolean
Private mBuildCount As Long
Private mLookupCount As Long

'------------------------------------------------------------------------------
' Returns the requested translation, then canonical English, then a visible
' missing-text marker. Language ownership always remains with the caller.
'------------------------------------------------------------------------------

' Recherche une traduction après construction différée du catalogue. Signale une clé inconnue ou un recours linguistique et renvoie l'anglais disponible, sinon un marqueur de texte manquant.
Public Function TextCatalog_Get(ByVal messageKey As String, ByVal languageKey As String) As String

    Dim normalizedKey As String
    Dim normalizedLanguage As String
    Dim translations As Object

    TextCatalog_EnsureBuilt
    mLookupCount = mLookupCount + 1

    normalizedKey = TextCatalog_NormalizeMessageKey(messageKey)
    normalizedLanguage = TextCatalog_NormalizeLanguageKey(languageKey)

    If Not mTextsByKey.exists(normalizedKey) Then
        TextCatalog_RecordDiagnostic "UNKNOWN_KEY", normalizedKey & "/" & normalizedLanguage
        TextCatalog_Get = TextCatalog_MissingMarker(normalizedKey, normalizedLanguage)
        Exit Function
    End If

    Set translations = mTextsByKey(normalizedKey)
    If translations.exists(normalizedLanguage) Then
        If Len(CStr(translations(normalizedLanguage))) > 0 Then
            TextCatalog_Get = CStr(translations(normalizedLanguage))
            Exit Function
        End If
    End If

    If normalizedLanguage <> TEXT_LANGUAGE_EN Then
        TextCatalog_RecordDiagnostic "LANGUAGE_FALLBACK", normalizedKey & "/" & normalizedLanguage
    Else
        TextCatalog_RecordDiagnostic "MISSING_ENGLISH", normalizedKey
    End If

    If translations.exists(TEXT_LANGUAGE_EN) Then
        If Len(CStr(translations(TEXT_LANGUAGE_EN))) > 0 Then
            TextCatalog_Get = CStr(translations(TEXT_LANGUAGE_EN))
            Exit Function
        End If
    End If

    TextCatalog_Get = TextCatalog_MissingMarker(normalizedKey, normalizedLanguage)

End Function

'------------------------------------------------------------------------------
' Formats a localized template with named arguments. The caller creates the
' argument dictionary through TextCatalog_Arguments or an equivalent object.
'------------------------------------------------------------------------------

' Remplace les paramètres du modèle traduit par les valeurs nommées et relève les paramètres absents ou superflus. Les valeurs insérées restent du texte opaque et ne sont pas interprétées à nouveau.
Public Function TextCatalog_Format( _
    ByVal messageKey As String, _
    ByVal languageKey As String, _
    ByVal namedArguments As Object) As String

    Dim localizedText As String
    Dim placeholders As Object
    Dim placeholderName As Variant
    Dim argumentName As Variant
    Dim result As String
    Dim cursor As Long
    Dim openPosition As Long
    Dim closePosition As Long
    Dim tokenName As String
    Dim tokenText As String

    localizedText = TextCatalog_Get(messageKey, languageKey)
    Set placeholders = TextCatalog_ExtractPlaceholders(localizedText)

    For Each placeholderName In placeholders.keys
        If Not namedArguments Is Nothing Then
            If Not namedArguments.exists(CStr(placeholderName)) Then
                TextCatalog_RecordDiagnostic "MISSING_ARGUMENT", _
                    TextCatalog_NormalizeMessageKey(messageKey) & "/" & CStr(placeholderName)
            End If
        Else
            TextCatalog_RecordDiagnostic "MISSING_ARGUMENT", _
                TextCatalog_NormalizeMessageKey(messageKey) & "/" & CStr(placeholderName)
        End If
    Next placeholderName

    If Not namedArguments Is Nothing Then
        For Each argumentName In namedArguments.keys
            If Not placeholders.exists(CStr(argumentName)) Then
                TextCatalog_RecordDiagnostic "EXTRA_ARGUMENT", _
                    TextCatalog_NormalizeMessageKey(messageKey) & "/" & CStr(argumentName)
            End If
        Next argumentName
    End If

    ' Read tokens only from the original template; inserted values are opaque text.
    cursor = 1
    Do
        openPosition = InStr(cursor, localizedText, "{", vbBinaryCompare)
        If openPosition = 0 Then Exit Do
        closePosition = InStr(openPosition + 1, localizedText, "}", vbBinaryCompare)
        If closePosition = 0 Then Exit Do
        result = result & Mid$(localizedText, cursor, openPosition - cursor)
        tokenName = Mid$(localizedText, openPosition + 1, closePosition - openPosition - 1)
        tokenText = Mid$(localizedText, openPosition, closePosition - openPosition + 1)
        If Len(tokenName) > 0 And Not namedArguments Is Nothing Then
            If namedArguments.exists(tokenName) Then tokenText = CStr(namedArguments(tokenName))
        End If
        result = result & tokenText
        cursor = closePosition + 1
    Loop
    TextCatalog_Format = result & Mid$(localizedText, cursor)

End Function

'------------------------------------------------------------------------------
' Creates a binary-compare named-argument dictionary from name/value pairs.
'------------------------------------------------------------------------------

' Construit le dictionnaire des paramètres d'un message à partir de couples nom/valeur, en refusant les couples incomplets et les noms vides ou répétés.
Public Function TextCatalog_Arguments(ParamArray nameValuePairs() As Variant) As Object

    Dim arguments As Object
    Dim pairCount As Long
    Dim i As Long
    Dim argumentName As String

    Set arguments = CreateObject("Scripting.Dictionary")
    arguments.CompareMode = vbBinaryCompare

    pairCount = TextCatalog_ParamArrayLength(nameValuePairs)
    If pairCount Mod 2 <> 0 Then
        Err.Raise vbObjectError + 5401, "TextCatalog_Arguments", _
            TextCatalogBootstrap_ErrorWire("TEXTCATALOG.ERROR.ARGUMENT_PAIRS")
    End If

    For i = 0 To pairCount - 1 Step 2
        argumentName = CStr(nameValuePairs(i))
        If Len(argumentName) = 0 Then
            Err.Raise vbObjectError + 5402, "TextCatalog_Arguments", _
                TextCatalogBootstrap_ErrorWire("TEXTCATALOG.ERROR.EMPTY_ARGUMENT_NAME")
        End If
        If arguments.exists(argumentName) Then
            Err.Raise vbObjectError + 5403, "TextCatalog_Arguments", _
                TextCatalogBootstrap_ErrorWire( _
                    "TEXTCATALOG.ERROR.DUPLICATE_ARGUMENT", argumentName)
        End If
        arguments.Add argumentName, nameValuePairs(i + 1)
    Next i

    Set TextCatalog_Arguments = arguments

End Function

'------------------------------------------------------------------------------
' Validates uniqueness, completeness and placeholder parity for FR and EN.
'------------------------------------------------------------------------------

' Contrôle que chaque clé possède des textes français et anglais non vides avec les mêmes paramètres nommés ; renvoie PASS ou les anomalies.
Public Function TextCatalog_ValidateAll() As String

    Dim validationErrors As Collection
    Dim messageKey As Variant
    Dim translations As Object
    Dim englishSignature As String
    Dim frenchSignature As String

    TextCatalog_EnsureBuilt
    Set validationErrors = New Collection

    For Each messageKey In mTextsByKey.keys
        Set translations = mTextsByKey(CStr(messageKey))

        If Not translations.exists(TEXT_LANGUAGE_EN) Then
            validationErrors.Add CStr(messageKey) & ": missing EN"
        ElseIf Len(CStr(translations(TEXT_LANGUAGE_EN))) = 0 Then
            validationErrors.Add CStr(messageKey) & ": empty EN"
        End If

        If Not translations.exists(TEXT_LANGUAGE_FR) Then
            validationErrors.Add CStr(messageKey) & ": missing FR"
        ElseIf Len(CStr(translations(TEXT_LANGUAGE_FR))) = 0 Then
            validationErrors.Add CStr(messageKey) & ": empty FR"
        End If

        If translations.exists(TEXT_LANGUAGE_EN) And translations.exists(TEXT_LANGUAGE_FR) Then
            englishSignature = TextCatalog_PlaceholderSignature(CStr(translations(TEXT_LANGUAGE_EN)))
            frenchSignature = TextCatalog_PlaceholderSignature(CStr(translations(TEXT_LANGUAGE_FR)))
            If englishSignature <> frenchSignature Then
                validationErrors.Add CStr(messageKey) & ": placeholder mismatch EN=" & _
                    englishSignature & " FR=" & frenchSignature
            End If
        End If
    Next messageKey

    If validationErrors.count = 0 Then
        TextCatalog_ValidateAll = "PASS"
    Else
        TextCatalog_ValidateAll = TextCatalog_JoinCollection(validationErrors, vbCrLf)
    End If

End Function


' Garantit que le catalogue est construit puis expose le nombre de constructions réussies en session.
Public Function TextCatalog_BuildCount() As Long
    TextCatalog_EnsureBuilt
    TextCatalog_BuildCount = mBuildCount
End Function


' Expose le nombre de consultations de texte effectuées depuis la dernière remise à zéro.
Public Function TextCatalog_LookupCount() As Long
    TextCatalog_LookupCount = mLookupCount
End Function


' Indique combien d'anomalies de recherche ou de formatage ont été enregistrées en mémoire.
Public Function TextCatalog_DiagnosticCount() As Long
    TextCatalog_EnsureDiagnostics
    TextCatalog_DiagnosticCount = mDiagnostics.count
End Function


' Retourne un diagnostic du catalogue par son rang et refuse un indice hors limites.
Public Function TextCatalog_Diagnostic(ByVal Index As Long) As String
    TextCatalog_EnsureDiagnostics
    If Index < 1 Or Index > mDiagnostics.count Then
        Err.Raise vbObjectError + 5404, "TextCatalog_Diagnostic", _
            TextCatalogBootstrap_ErrorWire("TEXTCATALOG.ERROR.DIAGNOSTIC_INDEX")
    End If
    TextCatalog_Diagnostic = CStr(mDiagnostics(Index))
End Function

' Release-audit inventory. Equal translations are not automatically defects:
' technical tokens and canonical business values may legitimately be identical.

' Liste les clés dont les textes français et anglais sont identiques pour permettre leur revue humaine, sans les déclarer automatiquement erronées.
Public Function TextCatalog_IdenticalTranslationKeys() As String

    Dim messageKey As Variant
    Dim translations As Object
    Dim result As String

    TextCatalog_EnsureBuilt
    For Each messageKey In mTextsByKey.keys
        Set translations = mTextsByKey(CStr(messageKey))
        If translations.exists(TEXT_LANGUAGE_EN) And _
           translations.exists(TEXT_LANGUAGE_FR) Then
            If CStr(translations(TEXT_LANGUAGE_EN)) = CStr(translations(TEXT_LANGUAGE_FR)) Then
                If Len(result) > 0 Then result = result & vbCrLf
                result = result & CStr(messageKey)
            End If
        End If
    Next messageKey

    TextCatalog_IdenticalTranslationKeys = result
End Function


' Produit l'inventaire des traductions identiques avec leur texte, en représentant les retours de ligne sur une seule ligne d'export.
Public Function TextCatalog_IdenticalTranslationInventory() As String

    Dim messageKey As Variant
    Dim translations As Object
    Dim result As String

    TextCatalog_EnsureBuilt
    For Each messageKey In mTextsByKey.keys
        Set translations = mTextsByKey(CStr(messageKey))
        If translations.exists(TEXT_LANGUAGE_EN) And _
           translations.exists(TEXT_LANGUAGE_FR) Then
            If CStr(translations(TEXT_LANGUAGE_EN)) = CStr(translations(TEXT_LANGUAGE_FR)) Then
                If Len(result) > 0 Then result = result & vbCrLf
                result = result & CStr(messageKey) & vbTab & _
                    Replace$(CStr(translations(TEXT_LANGUAGE_EN)), vbCrLf, "\\n")
            End If
        End If
    Next messageKey

    TextCatalog_IdenticalTranslationInventory = result
End Function

' Harness-only reset. Product language changes never call this procedure.

' Vide explicitement le catalogue, ses diagnostics et ses compteurs pour repartir d'une session de test propre.
Public Sub TextCatalog_ResetForTests()
    Set mTextsByKey = Nothing
    Set mDiagnostics = Nothing
    mCatalogBuilt = False
    mCatalogBuilding = False
    mBuildCount = 0
    mLookupCount = 0
End Sub


' Assemble une seule fois les fournisseurs de textes dans un dictionnaire candidat avant de le publier en mémoire. Refuse une construction récursive et abandonne le candidat en cas d'erreur.
Private Sub TextCatalog_EnsureBuilt()

    Dim candidateTexts As Object

    If mCatalogBuilt Then Exit Sub
    If mCatalogBuilding Then
        Err.Raise vbObjectError + 5405, "TextCatalog_EnsureBuilt", _
            TextCatalogBootstrap_ErrorWire("TEXTCATALOG.ERROR.RECURSIVE_BUILD")
    End If

    On Error GoTo BuildFailed
    mCatalogBuilding = True

    Set candidateTexts = CreateObject("Scripting.Dictionary")
    candidateTexts.CompareMode = vbBinaryCompare

    TextCatalog_ImportDefinitions candidateTexts, _
        "BOOTSTRAP", TextCatalogBootstrap_Definitions()
    TextCatalog_ImportDefinitions candidateTexts, _
        "COMMON", TextCatalogCommon_Definitions()
    TextCatalog_ImportDefinitions candidateTexts, _
        "NAV", TextCatalogNavigation_Definitions()
    TextCatalog_ImportDefinitions candidateTexts, _
        "DIAG", TextCatalogDiagnostics_Definitions()
    TextCatalog_ImportDefinitions candidateTexts, _
        "VISIBLE_HEADER", VisibleTableSchema_TextCatalogDefinitions()
    TextCatalog_ImportDefinitions candidateTexts, _
        "WBS", TextCatalogWBS_Definitions()
    TextCatalog_ImportDefinitions candidateTexts, _
        "GANTT", TextCatalogGantt_Definitions()
    TextCatalog_ImportDefinitions candidateTexts, _
        "SCURVE", TextCatalogSCurve_Definitions()
    TextCatalog_ImportDefinitions candidateTexts, _
        "SETTINGS", TextCatalogSettings_Definitions()
    TextCatalog_ImportDefinitions candidateTexts, _
        "CONSTRAINTS", TextCatalogConstraints_Definitions()
    TextCatalog_ImportDefinitions candidateTexts, _
        "DASHBOARD", TextCatalogDashboard_Definitions()
    TextCatalog_ImportDefinitions candidateTexts, _
        "RIBBON", TextCatalogRibbon_Definitions()
    TextCatalog_ImportDefinitions candidateTexts, _
        "MIGRATION", TextCatalogMigration_Definitions()
    TextCatalog_ImportDefinitions candidateTexts, _
        "WELCOME", TextCatalogWelcome_Definitions()
    TextCatalog_ImportDefinitions candidateTexts, _
        "TUTORIAL", TextCatalogTutorial_Definitions()
    TextCatalog_ImportDefinitions candidateTexts, _
        "FINANCE", TextCatalogFinance_Definitions()

    Set mTextsByKey = candidateTexts
    mCatalogBuilt = True
    mCatalogBuilding = False
    mBuildCount = mBuildCount + 1
    Exit Sub

BuildFailed:
    mCatalogBuilding = False
    Set mTextsByKey = Nothing
    Err.Raise Err.number, "TextCatalog_EnsureBuilt", Err.description

End Sub


' Ajoute les textes anglais et français d'un fournisseur au catalogue candidat, en refusant les définitions non structurées et les clés déjà présentes.
Private Sub TextCatalog_ImportDefinitions( _
    ByVal targetTexts As Object, _
    ByVal providerName As String, _
    ByVal definitions As Variant)

    Dim definition As Variant
    Dim messageKey As String
    Dim translations As Object

    For Each definition In definitions
        If Not IsArray(definition) Then
            Err.Raise vbObjectError + 5406, "TextCatalog_ImportDefinitions", _
                TextCatalogBootstrap_ErrorWire( _
                    "TEXTCATALOG.ERROR.INVALID_DEFINITION", providerName)
        End If

        messageKey = TextCatalog_NormalizeMessageKey(CStr(definition(0)))
        If targetTexts.exists(messageKey) Then
            Err.Raise vbObjectError + 5407, "TextCatalog_ImportDefinitions", _
                TextCatalogBootstrap_ErrorWire( _
                    "TEXTCATALOG.ERROR.DUPLICATE_KEY", messageKey)
        End If

        Set translations = CreateObject("Scripting.Dictionary")
        translations.CompareMode = vbBinaryCompare
        translations.Add TEXT_LANGUAGE_EN, CStr(definition(1))
        translations.Add TEXT_LANGUAGE_FR, CStr(definition(2))
        targetTexts.Add messageKey, translations
    Next definition

End Sub


' Uniformise les clés de messages en majuscules sans espaces périphériques avant leur recherche.
Private Function TextCatalog_NormalizeMessageKey(ByVal messageKey As String) As String
    TextCatalog_NormalizeMessageKey = UCase$(Trim$(messageKey))
End Function


' Nettoie la clé de langue demandée et interprète une langue vide comme une demande d'anglais.
Private Function TextCatalog_NormalizeLanguageKey(ByVal languageKey As String) As String
    Dim normalized As String
    normalized = UCase$(Trim$(languageKey))
    If Len(normalized) = 0 Then normalized = TEXT_LANGUAGE_EN
    TextCatalog_NormalizeLanguageKey = normalized
End Function


' Compose un marqueur visible contenant la clé et la langue lorsque le catalogue ne peut fournir de texte.
Private Function TextCatalog_MissingMarker(ByVal messageKey As String, ByVal languageKey As String) As String
    TextCatalog_MissingMarker = MISSING_TEXT_PREFIX & messageKey & "/" & languageKey & "]"
End Function


' Recense sans doublon les noms placés entre accolades dans un modèle de message.
Private Function TextCatalog_ExtractPlaceholders(ByVal value As String) As Object

    Dim result As Object
    Dim openPosition As Long
    Dim closePosition As Long
    Dim placeholderName As String

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbBinaryCompare
    openPosition = 1

    Do
        openPosition = InStr(openPosition, value, "{", vbBinaryCompare)
        If openPosition = 0 Then Exit Do
        closePosition = InStr(openPosition + 1, value, "}", vbBinaryCompare)
        If closePosition = 0 Then Exit Do

        placeholderName = Mid$(value, openPosition + 1, closePosition - openPosition - 1)
        If Len(placeholderName) > 0 Then
            If Not result.exists(placeholderName) Then result.Add placeholderName, True
        End If
        openPosition = closePosition + 1
    Loop

    Set TextCatalog_ExtractPlaceholders = result

End Function


' Trie les paramètres d'un texte pour comparer leurs ensembles entre les deux langues, indépendamment de leur ordre d'apparition.
Private Function TextCatalog_PlaceholderSignature(ByVal value As String) As String

    Dim placeholders As Object
    Dim names As Variant
    Dim i As Long
    Dim j As Long
    Dim swapValue As String

    Set placeholders = TextCatalog_ExtractPlaceholders(value)
    If placeholders.count = 0 Then Exit Function

    names = placeholders.keys
    For i = LBound(names) To UBound(names) - 1
        For j = i + 1 To UBound(names)
            If StrComp(CStr(names(i)), CStr(names(j)), vbBinaryCompare) > 0 Then
                swapValue = CStr(names(i))
                names(i) = names(j)
                names(j) = swapValue
            End If
        Next j
    Next i
    TextCatalog_PlaceholderSignature = Join(names, "|")

End Function


' Ajoute un code et son détail au journal en mémoire du catalogue.
Private Sub TextCatalog_RecordDiagnostic(ByVal diagnosticCode As String, ByVal detail As String)
    TextCatalog_EnsureDiagnostics
    mDiagnostics.Add diagnosticCode & ":" & detail
End Sub


' Crée la collection de diagnostics au premier besoin sans construire les textes.
Private Sub TextCatalog_EnsureDiagnostics()
    If mDiagnostics Is Nothing Then Set mDiagnostics = New Collection
End Sub


' Compte les éléments reçus dans les arguments variables, y compris le cas où aucun élément n'est fourni.
Private Function TextCatalog_ParamArrayLength(ByVal values As Variant) As Long
    On Error GoTo EmptyArray
    TextCatalog_ParamArrayLength = UBound(values) - LBound(values) + 1
    Exit Function
EmptyArray:
    TextCatalog_ParamArrayLength = 0
End Function


' Assemble les lignes d'une collection en un texte séparé, notamment pour rendre les anomalies de validation.
Private Function TextCatalog_JoinCollection(ByVal values As Collection, ByVal separator As String) As String

    Dim parts() As String
    Dim i As Long

    ReDim parts(0 To values.count - 1)
    For i = 1 To values.count
        parts(i - 1) = CStr(values(i))
    Next i
    TextCatalog_JoinCollection = Join(parts, separator)

End Function


