Attribute VB_Name = "mod_CalcCoreShared"
Option Explicit

' Nom et mission : mod_CalcCoreShared rassemble les opérations élémentaires du calcul sur les tableaux en mémoire.
' Responsabilité : accéder aux champs nommés, gérer sorties et erreurs d'une ligne, choisir les sources de dates et contrôler les colonnes requises.
' Entrées : tableau de tâches, numéro de ligne, correspondance de colonnes, dates et messages de calcul.
' Sorties : valeurs lues ou modifiées en mémoire, triplets de dates et durée, indicateurs d'erreur et contrôles de structure.
' Interactions : les moteurs Core utilisent ces helpers ; les durées passent par le calendrier commun et les diagnostics par le catalogue de textes.
' Limites : aucun accès direct aux cellules, aucune orchestration de workflow ni projection graphique ; la priorité des dates sources ne remplace pas la résolution des dépendances.


' Lit un champ nommé dans la ligne de données et renvoie une valeur vide si la correspondance de colonnes ne le contient pas.
Public Function Core_GetVal( _
    ByRef dataArr As Variant, _
    ByVal rowIdx As Long, _
    ByVal mapCol As Object, _
    ByVal colName As String) As Variant

    If mapCol Is Nothing Then
        Core_GetVal = Empty
        Exit Function
    End If

    If Not mapCol.Exists(colName) Then
        Core_GetVal = Empty
        Exit Function
    End If

    Core_GetVal = dataArr(rowIdx, mapCol(colName))

End Function

' Écrit un champ dans le tableau en mémoire seulement si sa colonne est connue, sans toucher à Excel.
Public Sub Core_SetVal( _
    ByRef dataArr As Variant, _
    ByVal rowIdx As Long, _
    ByVal mapCol As Object, _
    ByVal colName As String, _
    ByVal newValue As Variant)

    If mapCol Is Nothing Then Exit Sub
    If Not mapCol.Exists(colName) Then Exit Sub

    dataArr(rowIdx, mapCol(colName)) = newValue

End Sub

' Vérifie qu'un champ connu porte une valeur au sens du prédicat commun, pour distinguer une donnée absente d'une donnée renseignée.
Public Function Core_HasVal( _
    ByRef dataArr As Variant, _
    ByVal rowIdx As Long, _
    ByVal mapCol As Object, _
    ByVal colName As String) As Boolean

    Dim v As Variant

    If mapCol Is Nothing Then Exit Function
    If Not mapCol.Exists(colName) Then Exit Function

    v = dataArr(rowIdx, mapCol(colName))
    Core_HasVal = HasValue(v)

End Function

' Réinitialise dates et durée calculées ainsi que les deux champs d'erreur d'une ligne avant son nouveau calcul.
Public Sub Core_ClearCalcOutputs_Row( _
    ByRef dataArr As Variant, _
    ByVal rowIdx As Long, _
    ByVal mapCol As Object)

    Core_SetVal dataArr, rowIdx, mapCol, "Calculated Start", Empty
    Core_SetVal dataArr, rowIdx, mapCol, "Calculated Finish", Empty
    Core_SetVal dataArr, rowIdx, mapCol, "Calculated Duration", Empty
    Core_SetVal dataArr, rowIdx, mapCol, "Error flag", ""
    Core_SetVal dataArr, rowIdx, mapCol, "ErrorMsg", ""

End Sub

' Efface les sorties de calcul et états d'erreur de toutes les lignes du tableau pour préparer un recalcul complet.
Public Sub Core_ClearAllCalcOutputs( _
    ByRef dataArr As Variant, _
    ByVal mapCol As Object)

    Dim r As Long

    If IsEmpty(dataArr) Then Exit Sub

    For r = LBound(dataArr, 1) To UBound(dataArr, 1)
        Core_ClearCalcOutputs_Row dataArr, r, mapCol
    Next r

End Sub

' Interprète l'indicateur IsSummary sous ses formes booléenne, textuelle ou numérique pour reconnaître une tâche de synthèse.
Public Function Core_IsSummaryRow( _
    ByRef dataArr As Variant, _
    ByVal rowIdx As Long, _
    ByVal mapCol As Object) As Boolean

    Dim v As Variant
    Dim txt As String

    If mapCol Is Nothing Then Exit Function
    If Not mapCol.Exists("IsSummary") Then Exit Function

    v = Core_GetVal(dataArr, rowIdx, mapCol, "IsSummary")

    Select Case VarType(v)
        Case vbBoolean
            Core_IsSummaryRow = CBool(v)
            Exit Function

        Case vbString
            txt = Trim$(LCase$(CStr(v)))
            Core_IsSummaryRow = (txt = "true" Or txt = "1" Or txt = "yes" Or txt = "summary")
            Exit Function

        Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency
            Core_IsSummaryRow = (CDbl(v) <> 0)
            Exit Function
    End Select

    Core_IsSummaryRow = False

End Function

' Calcule la durée inclusive entre deux dates avec le calendrier commun, ou laisse la durée vide si l'une des dates manque.
Public Function Core_CalcInclusiveDuration( _
    ByVal startVal As Variant, _
    ByVal finishVal As Variant, _
    Optional ByVal calendarType As String = "") As Variant

    Dim perfScope As clsPerfScope

    Set perfScope = Profiler_BeginScope("Core_CalcInclusiveDuration", "Calendar Calculation")

    If Not HasValue(startVal) Then
        Core_CalcInclusiveDuration = Empty
        Exit Function
    End If

    If Not HasValue(finishVal) Then
        Core_CalcInclusiveDuration = Empty
        Exit Function
    End If

    Core_CalcInclusiveDuration = DateDiffWorkingDays(startVal, finishVal, calendarType)

End Function

' Pose ensemble le début, la fin et la durée calculés dans la ligne, en recalculant la durée avec le calendrier fourni.
Public Sub Core_SetCalcTriplet( _
    ByRef dataArr As Variant, _
    ByVal rowIdx As Long, _
    ByVal mapCol As Object, _
    ByVal startVal As Variant, _
    ByVal finishVal As Variant, _
    Optional ByVal calendarType As String = "")

    Dim durVal As Variant

    Core_SetVal dataArr, rowIdx, mapCol, "Calculated Start", startVal
    Core_SetVal dataArr, rowIdx, mapCol, "Calculated Finish", finishVal

    durVal = Core_CalcInclusiveDuration(startVal, finishVal, calendarType)
    Core_SetVal dataArr, rowIdx, mapCol, "Calculated Duration", durVal

End Sub

' Écrit ou retire le marqueur ERROR d'une ligne en mémoire selon l'état transmis par le moteur.
Public Sub Core_SetErrorFlag_Row( _
    ByRef dataArr As Variant, _
    ByVal rowIdx As Long, _
    ByVal mapCol As Object, _
    ByVal isError As Boolean)

    If isError Then
        Core_SetVal dataArr, rowIdx, mapCol, "Error flag", "ERROR"
    Else
        Core_SetVal dataArr, rowIdx, mapCol, "Error flag", ""
    End If

End Sub

' Ajoute un message non vide à la ligne sans répéter une entrée déjà présente et marque éventuellement la ligne en erreur.
Public Sub Core_AddErrorMessage_Row( _
    ByRef dataArr As Variant, _
    ByVal rowIdx As Long, _
    ByVal mapCol As Object, _
    ByVal msgText As String, _
    Optional ByVal markError As Boolean = True)

    Dim currentMsg As String

    If Trim$(msgText) = "" Then Exit Sub

    currentMsg = Trim$(CStr(Core_GetVal(dataArr, rowIdx, mapCol, "ErrorMsg")))

    If currentMsg = "" Then
        Core_SetVal dataArr, rowIdx, mapCol, "ErrorMsg", msgText
    ElseIf Not Core_ErrorMessageListContainsExact(currentMsg, msgText) Then
        Core_SetVal dataArr, rowIdx, mapCol, "ErrorMsg", currentMsg & " / " & msgText
    End If

    If markError Then
        Core_SetErrorFlag_Row dataArr, rowIdx, mapCol, True
    End If

End Sub


' Recherche une entrée entière dans une liste de messages séparés par des barres obliques, sans confondre une sous-chaîne avec un message déjà présent.
Private Function Core_ErrorMessageListContainsExact( _
    ByVal currentMessages As String, _
    ByVal candidateMessage As String) As Boolean

    Dim parts As Variant
    Dim part As Variant

    parts = Split(currentMessages, " / ")
    For Each part In parts
        If StrComp(Trim$(CStr(part)), Trim$(candidateMessage), vbTextCompare) = 0 Then
            Core_ErrorMessageListContainsExact = True
            Exit Function
        End If
    Next part

End Function

' Retire le marqueur d'erreur et le texte de diagnostic d'une ligne lorsque son état doit être réinitialisé.
Public Sub Core_ClearErrorState_Row( _
    ByRef dataArr As Variant, _
    ByVal rowIdx As Long, _
    ByVal mapCol As Object)

    Core_SetErrorFlag_Row dataArr, rowIdx, mapCol, False
    Core_SetVal dataArr, rowIdx, mapCol, "ErrorMsg", ""

End Sub

' Retient la plus tardive de deux dates disponibles, ou la seule date présente lorsqu'une borne manque.
Public Function Core_MaxDateIfBoth( _
    ByVal leftVal As Variant, _
    ByVal rightVal As Variant) As Variant

    If HasValue(leftVal) And HasValue(rightVal) Then
        Core_MaxDateIfBoth = maxDate(leftVal, rightVal)
    ElseIf HasValue(leftVal) Then
        Core_MaxDateIfBoth = leftVal
    ElseIf HasValue(rightVal) Then
        Core_MaxDateIfBoth = rightVal
    Else
        Core_MaxDateIfBoth = Empty
    End If

End Function

' Retient la plus ancienne de deux dates disponibles et conserve une date isolée si l'autre manque.
Public Function Core_MinDateIfBoth( _
    ByVal leftVal As Variant, _
    ByVal rightVal As Variant) As Variant

    If HasValue(leftVal) And HasValue(rightVal) Then
        If CDbl(leftVal) <= CDbl(rightVal) Then
            Core_MinDateIfBoth = leftVal
        Else
            Core_MinDateIfBoth = rightVal
        End If
    ElseIf HasValue(leftVal) Then
        Core_MinDateIfBoth = leftVal
    ElseIf HasValue(rightVal) Then
        Core_MinDateIfBoth = rightVal
    Else
        Core_MinDateIfBoth = Empty
    End If

End Function

' Choisit le début source selon la priorité réel, prévisionnel puis référence, sans appliquer les contraintes du réseau.
Public Function Core_GetSourceStart( _
    ByRef dataArr As Variant, _
    ByVal rowIdx As Long, _
    ByVal mapCol As Object) As Variant

    If Core_HasVal(dataArr, rowIdx, mapCol, "Actual Start") Then
        Core_GetSourceStart = Core_GetVal(dataArr, rowIdx, mapCol, "Actual Start")
    ElseIf Core_HasVal(dataArr, rowIdx, mapCol, "Forecast Start") Then
        Core_GetSourceStart = Core_GetVal(dataArr, rowIdx, mapCol, "Forecast Start")
    ElseIf Core_HasVal(dataArr, rowIdx, mapCol, "Baseline Start") Then
        Core_GetSourceStart = Core_GetVal(dataArr, rowIdx, mapCol, "Baseline Start")
    Else
        Core_GetSourceStart = Empty
    End If

End Function

' Choisit la fin réelle puis prévisionnelle ; une fin de référence n'est pas utilisée comme repli par cet accès.
Public Function Core_GetSourceFinish( _
    ByRef dataArr As Variant, _
    ByVal rowIdx As Long, _
    ByVal mapCol As Object) As Variant

    If Core_HasVal(dataArr, rowIdx, mapCol, "Actual Finish") Then
        Core_GetSourceFinish = Core_GetVal(dataArr, rowIdx, mapCol, "Actual Finish")
    ElseIf Core_HasVal(dataArr, rowIdx, mapCol, "Forecast Finish") Then
        Core_GetSourceFinish = Core_GetVal(dataArr, rowIdx, mapCol, "Forecast Finish")
    Else
        Core_GetSourceFinish = Empty
    End If

End Function

' Réunit toutes les colonnes obligatoires absentes dans un même diagnostic et interrompt le calcul avant qu'il n'utilise une structure incomplète.
Public Sub Core_RequireColumns( _
    ByVal mapCol As Object, _
    ByVal requiredCols As Variant, _
    ByVal contextName As String)

    Dim c As Variant
    Dim missing As String

    missing = ""

    For Each c In requiredCols
        If Not mapCol.Exists(CStr(c)) Then
            If missing <> "" Then missing = missing & vbCrLf
            missing = missing & "- " & CStr(c)
        End If
    Next c

    If missing <> "" Then
    Err.Raise vbObjectError + 701, "Core_RequireColumns", _
        PlanningMessageText_Format("DIAG.TECH.MISSING_REQUIRED_COLUMNS", _
            TextCatalog_Arguments("Context", contextName, "Columns", missing), _
            TextCatalog_Arguments("Context", contextName, "Columns", missing))
    End If

End Sub

