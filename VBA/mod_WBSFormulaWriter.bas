Attribute VB_Name = "mod_WBSFormulaWriter"
Option Explicit

' Nom et mission : mod_WBSFormulaWriter rétablit les formules des colonnes automatiques de la WBS.
' Responsabilité : fournir les formules de fin de référence, durée réelle et durée calculée et les remettre en place seulement si leur contenu diffère.
' Entrées : table WBS, clés de colonnes du schéma, calendrier de chaque ligne et format de date des options.
' Sorties : formules structurées et formats des trois colonnes, sous autorisation d'écriture explicitement limitée.
' Interactions : le schéma construit les références localisées ; le calendrier fournit le motif de jours non travaillés ; le garde WBS autorise l'écriture et la console signale les échecs.
' Limites : ne remplace pas le moteur des dépendances ; les formules utilisent les fonctions Excel de jours ouvrés et ce module ne doit écrire aucune autre colonne métier.


' Rétablit les formules et formats des trois colonnes automatiques sous un périmètre d'écriture WBS autorisé, qu'elle referme même en cas d'erreur avant de présenter le diagnostic.
Public Sub RestoreWBSFormulaColumns(ByVal tblWBS As ListObject)

    Dim perfScope As clsPerfScope
    Dim consoleMessages As Collection
    Dim authorizedFields As Variant
    Dim baselineFinishCol As ListColumn
    Dim actualDurationCol As ListColumn
    Dim calculatedDurationCol As ListColumn
    Dim writeScopeToken As Long
    Dim errorNumber As Long
    Dim errorDescription As String
    Dim dateFormat As String

    Set perfScope = Profiler_BeginScope("RestoreWBSFormulaColumns", "Excel Formula Restore")

    On Error GoTo SafeExit

    Set consoleMessages = New Collection

    If tblWBS Is Nothing Then Exit Sub
    If tblWBS.DataBodyRange Is Nothing Then Exit Sub

    Set baselineFinishCol = SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_BASELINE_FINISH)
    Set actualDurationCol = SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_ACTUAL_DURATION)
    Set calculatedDurationCol = SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_CALCULATED_DURATION)

    authorizedFields = Array( _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_BASELINE_FINISH), _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_ACTUAL_DURATION), _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_CALCULATED_DURATION))
    dateFormat = Settings_GetDateNumberFormat()
    writeScopeToken = OpenAuthorizedWBSWriteScope( _
        "RestoreWBSFormulaColumns", authorizedFields)

    If Not baselineFinishCol Is Nothing Then
        RestoreWBSFormulaColumnIfNeeded baselineFinishCol, _
            WBSFormulaWriter_ExpectedFormula(VTS_COL_BASELINE_FINISH), _
            dateFormat
    End If

    If Not actualDurationCol Is Nothing Then
        RestoreWBSFormulaColumnIfNeeded actualDurationCol, _
            WBSFormulaWriter_ExpectedFormula(VTS_COL_ACTUAL_DURATION), _
            "0"
    End If

    If Not calculatedDurationCol Is Nothing Then
        RestoreWBSFormulaColumnIfNeeded calculatedDurationCol, _
            WBSFormulaWriter_ExpectedFormula(VTS_COL_CALCULATED_DURATION), _
            "0"
    End If

SafeExit:
    errorNumber = Err.Number
    errorDescription = Err.Description
    On Error Resume Next
    CloseAuthorizedWBSWriteScope writeScopeToken
    On Error GoTo 0

    If errorNumber <> 0 Then
        If consoleMessages Is Nothing Then Set consoleMessages = New Collection
        WBSFormulaWriter_AddConsoleMessage consoleMessages, "STOP", _
            "DIAG.WBS_FORMULAS.RESTORE_ERROR", _
            TextCatalog_Arguments("Details", errorDescription)
        CalcBridge_ShowPlanningConsole consoleMessages
    End If

End Sub


' Construit la formule structurée de la colonne demandée avec les noms physiques du schéma et le calendrier de la ligne ; refuse les clés non prévues.
Public Function WBSFormulaWriter_ExpectedFormula(ByVal columnKey As String) As String
    Dim firstReference As String
    Dim secondReference As String
    Dim calendarPattern As String

    calendarPattern = "Calendar_ExcelWeekendPattern(" & SchemaStructuredRowReference(VTS_TABLE_WBS, VTS_COL_CAL) & ")"

    Select Case columnKey
        Case VTS_COL_BASELINE_FINISH
            firstReference = SchemaStructuredRowReference(VTS_TABLE_WBS, VTS_COL_BASELINE_START)
            secondReference = SchemaStructuredRowReference(VTS_TABLE_WBS, VTS_COL_BASELINE_DURATION)
            WBSFormulaWriter_ExpectedFormula = _
                "=IF(OR(" & firstReference & "=""""," & secondReference & "=""""),""""," & _
                "IF(" & secondReference & "<=0,"""",WORKDAY.INTL(" & firstReference & "-1," & secondReference & "," & calendarPattern & ")))"
        Case VTS_COL_ACTUAL_DURATION
            firstReference = SchemaStructuredRowReference(VTS_TABLE_WBS, VTS_COL_ACTUAL_START)
            secondReference = SchemaStructuredRowReference(VTS_TABLE_WBS, VTS_COL_ACTUAL_FINISH)
            WBSFormulaWriter_ExpectedFormula = _
                "=IF(OR(" & firstReference & "=""""," & secondReference & "=""""),""""," & _
                "IF(" & secondReference & "<" & firstReference & ","""",NETWORKDAYS.INTL(" & firstReference & "," & secondReference & "," & calendarPattern & ")))"
        Case VTS_COL_CALCULATED_DURATION
            firstReference = SchemaStructuredRowReference(VTS_TABLE_WBS, VTS_COL_CALCULATED_START)
            secondReference = SchemaStructuredRowReference(VTS_TABLE_WBS, VTS_COL_CALCULATED_FINISH)
            WBSFormulaWriter_ExpectedFormula = _
                "=IF(OR(" & firstReference & "=""""," & secondReference & "=""""),""""," & _
                "IF(" & secondReference & "<" & firstReference & ","""",NETWORKDAYS.INTL(" & firstReference & "," & secondReference & "," & calendarPattern & ")))"
        Case Else
            Err.Raise vbObjectError + 5298, "WBSFormulaWriter_ExpectedFormula", _
                PlanningMessageText_Format("WBS.ERROR.UNKNOWN_FORMULA_KEY", _
                    TextCatalog_Arguments("Key", columnKey), TextCatalog_Arguments("Key", columnKey))
    End Select
End Function

' Lit les formules d'une colonne en bloc et réécrit toute cette colonne si au moins une cellule diffère de la formule attendue. Corrige séparément le format, sans réécriture lorsque l'état est déjà conforme.
Private Sub RestoreWBSFormulaColumnIfNeeded( _
    ByVal targetColumn As ListColumn, _
    ByVal expectedFormula As String, _
    ByVal expectedNumberFormat As String)

    Dim targetRange As Range
    Dim currentFormulas As Variant
    Dim currentValue As Variant
    Dim currentFormat As Variant
    Dim rowCount As Long
    Dim r As Long
    Dim needsWrite As Boolean

    If targetColumn Is Nothing Then Exit Sub
    Set targetRange = targetColumn.DataBodyRange
    If targetRange Is Nothing Then Exit Sub

    rowCount = targetRange.Rows.Count
    currentFormulas = targetRange.Formula

    For r = 1 To rowCount
        If rowCount = 1 And Not IsArray(currentFormulas) Then
            currentValue = currentFormulas
        Else
            currentValue = currentFormulas(r, 1)
        End If

        If IsError(currentValue) Or IsNull(currentValue) Then
            needsWrite = True
        ElseIf StrComp(CStr(currentValue), expectedFormula, vbTextCompare) <> 0 Then
            needsWrite = True
        End If
    Next r

    If needsWrite Then targetRange.Formula = expectedFormula

    currentFormat = targetRange.NumberFormat
    If IsNull(currentFormat) Then
        targetRange.NumberFormat = expectedNumberFormat
    ElseIf StrComp(CStr(currentFormat), expectedNumberFormat, vbTextCompare) <> 0 Then
        targetRange.NumberFormat = expectedNumberFormat
    End If

End Sub

' Formate un diagnostic bilingue de restauration des formules et l'ajoute à la collection remise à la console commune.
Private Sub WBSFormulaWriter_AddConsoleMessage( _
    ByVal consoleMessages As Collection, _
    ByVal msgType As String, _
    ByVal messageKey As String, _
    Optional ByVal namedArguments As Object = Nothing)

    If consoleMessages Is Nothing Then Exit Sub

    CalcBridge_AddConsoleMessage consoleMessages, msgType, _
        PlanningMessageText_Format(messageKey, namedArguments, namedArguments)

End Sub
