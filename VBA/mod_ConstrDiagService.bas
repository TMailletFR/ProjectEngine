Attribute VB_Name = "mod_ConstrDiagService"
Option Explicit

' Nom et mission : mod_ConstrDiagService prépare les messages de validation des contraintes de planning.
' Responsabilité : enrichit un diagnostic avec l'identité de la tâche et transmet les avertissements au flux console commun.
' Entrées : ligne de contraintes chargée en mémoire, clés du message et de son explication, références éventuelles d'historique.
' Sorties : texte bilingue contextualisé et avertissement ajouté à la collection de l'appelant.
' Interactions : utilise le catalogue de textes, BiMsg et CalcBridge pour conserver le format et les références du système de messages.
' Limites : ne valide pas lui-même les types ou dates de contraintes et ne modifie pas le planning ; reçoit le diagnostic déjà décidé par son propriétaire métier.


' Compose les versions française et anglaise d'un diagnostic de contrainte avec explication facultative et contexte ID, WBS et nom de tâche.
Public Function BuildConstraintValidationMessage( _
    ByRef arrConstraints As Variant, _
    ByVal rowIdx As Long, _
    ByVal mapConstraints As Object, _
    ByVal messageKey As String, _
    Optional ByVal explanationKey As String = "") As String

    Dim idVal As String
    Dim wbsVal As String
    Dim taskName As String
    Dim frText As String
    Dim enText As String
    Dim frPrefix As String
    Dim enPrefix As String
    Dim frExplanation As String
    Dim enExplanation As String

    idVal = Trim$(CStr(arrConstraints(rowIdx, mapConstraints(VTS_COL_ID))))
    wbsVal = Trim$(CStr(arrConstraints(rowIdx, mapConstraints(VTS_COL_WBS))))
    taskName = Trim$(CStr(arrConstraints(rowIdx, mapConstraints(VTS_COL_TASK_NAME))))
    frPrefix = TextCatalog_Get(messageKey, TEXT_LANGUAGE_FR)
    enPrefix = TextCatalog_Get(messageKey, TEXT_LANGUAGE_EN)
    If Trim$(explanationKey) <> "" Then
        frExplanation = TextCatalog_Get(explanationKey, TEXT_LANGUAGE_FR)
        enExplanation = TextCatalog_Get(explanationKey, TEXT_LANGUAGE_EN)
    End If

    frText = frPrefix
    If Trim$(frExplanation) <> "" Then
        frText = frText & vbCrLf & vbCrLf & "-> " & frExplanation
    End If
    frText = frText & vbCrLf & vbCrLf & TextCatalog_Format( _
        "DIAG.COMMON.CONTEXT", _
        TEXT_LANGUAGE_FR, _
        TextCatalog_Arguments("Id", idVal, "Wbs", wbsVal, "Task", taskName))

    enText = enPrefix
    If Trim$(enExplanation) <> "" Then
        enText = enText & vbCrLf & vbCrLf & "-> " & enExplanation
    End If
    enText = enText & vbCrLf & vbCrLf & TextCatalog_Format( _
        "DIAG.COMMON.CONTEXT", _
        TEXT_LANGUAGE_EN, _
        TextCatalog_Arguments("Id", idVal, "Wbs", wbsVal, "Task", taskName))

    BuildConstraintValidationMessage = BiMsg(frText, enText)

End Function

' Ajoute un avertissement de contrainte au flux console en conservant ses informations d'historique et son reçu éventuel, sans réévaluer la règle métier.
Public Sub AddConstraintWarning( _
    ByVal consoleMessages As Collection, _
    ByVal messageText As String, _
    Optional ByVal historyHandled As Boolean = False, _
    Optional ByVal eventType As String = "", _
    Optional ByVal eventHash As String = "", _
    Optional ByVal historyReceipt As Object = Nothing)

    If consoleMessages Is Nothing Then Exit Sub

    CalcBridge_AddConsoleMessage consoleMessages, "WARNING", messageText, historyHandled, eventType, eventHash, _
        historyReceipt:=historyReceipt

End Sub

