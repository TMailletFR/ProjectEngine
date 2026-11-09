Attribute VB_Name = "mod_WBSButtons"
Option Explicit

' Nom et mission : mod_WBSButtons prépare la saisie WBS, son guide d'aide et les commandes de remise à zéro.
' Responsabilité : organise les réinitialisations, les validations de saisie, les repères de colonnes et leurs textes dans la langue WBS.
' Entrées : table tbl_WBS, schéma des colonnes, préférences de langue et de dates, textes du catalogue et confirmations utilisateur.
' Sorties : WBS vide préparée ou aide et formats actualisés ; appels aux mises à jour planning et aux services de remise à zéro.
' Interactions : utilise les commandes de calcul existantes, les services Finance, historique, tutoriel et paramètres, ainsi que la compatibilité des commentaires Excel.
' Limites : ne possède pas les moteurs de calcul ou de rendu ; les commandes principales sont présentées par le ruban. Les fonctions de harnais et compteurs servent à des vérifications explicites.


'===============================================================================
' DOMAINE / DOMAIN : WBS
'
' FR
' Possede Reset/Armageddon, les boutons WBS, leur langue, le guide de saisie et la mise en forme des inputs.
' Ne doit pas contourner les contrats publics des autres domaines.
'
' EN
' Owns Reset/Armageddon, WBS buttons, their language, the onboarding guide and input formatting.
' Must not bypass public contracts owned by other domains.
'
' CONTRATS / CONTRACTS : Armageddon, Reset_Planning, WBS_EnsureOnboardingGuide, Ensure_WBS_Main_Buttons, WBS_ApplyLanguage, WBS_SetLanguage, WBS_CurrentLanguage
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


Private Const RESET_PLANNING_EMPTY_WBS_ROWS As Long = 5

Private Const WBS_ONBOARDING_FONT_NAME As String = "Aptos Narrow"
Private Const WBS_ONBOARDING_FONT_SIZE As Double = 8
Private Const WBS_ONBOARDING_ROW_HEIGHT As Double = 14
Private gWBSLanguage As String
Private gWBSOnboardingLocalizedCheckCount As Long
Private gWBSOnboardingLocalizedRebuildCount As Long
Private gWBSOnboardingStructuralMutationCount As Long
Private gWBSOnboardingThreadedReadCount As Long
Private gWBSOnboardingThreadedAddCount As Long
Private gWBSOnboardingThreadedClearCount As Long

' Après autorisation et confirmation éventuelle, remet à zéro Finance et la WBS, lance la mise à jour complète puis efface tableau de bord, historique, acquittements et progression du tutoriel.
Public Sub Armageddon(Optional ByVal skipConfirmation As Boolean = False)
    If Not WorkbookSchema_UserActionAllowed() Then Exit Sub

    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim answer As VbMsgBoxResult
    Dim oldEvents As Boolean
    Dim oldScreenUpdating As Boolean

    oldEvents = Application.EnableEvents
    oldScreenUpdating = Application.ScreenUpdating

    On Error GoTo ErrHandler

    If Not skipConfirmation Then
        answer = MsgBox( _
            TextCatalog_Get("WBS.FULL_RESET.CONFIRMATION", EventHistory_CurrentLanguage()), _
            vbQuestion + vbYesNo + vbDefaultButton2, _
            TextCatalog_Get("WBS.FULL_RESET.TITLE", EventHistory_CurrentLanguage()))

        If answer <> vbYes Then Exit Sub
    End If

    If Not ProjectTutorial_StopForReset() Then Exit Sub
    Finance_Reset True
    Set ws = ThisWorkbook.Worksheets("WBS")
    Set tbl = ws.ListObjects("tbl_WBS")

    Application.EnableEvents = False
    Application.ScreenUpdating = False
    ResetPlanning_PrepareEmptyWBS ws, tbl
    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEvents

    Run_Full_Update True
    Reset_Dashboard
    ClearPlanningWarningAcknowledgements
    ClearPlanningEventHistory
    Migration_ResetMetadata
    Settings_ResetTutorialProgress
    ProjectWelcome_ResetTutorialVisit
    ProjectWelcome_ShowIfNeeded
    Exit Sub

ErrHandler:
    On Error Resume Next
    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEvents
    On Error GoTo 0

    WBSButtons_ShowConsoleError _
        "WBS.ERROR.FULL_RESET", _
        TextCatalog_Arguments("Details", Err.description)

End Sub

' Après confirmation, vide et prépare la WBS puis lance uniquement la mise à jour planning ; n'appelle pas les remises à zéro globales de l'historique ou du tableau de bord.
Public Sub Reset_Planning()
    If Not WorkbookSchema_UserActionAllowed() Then Exit Sub

    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim answer As VbMsgBoxResult
    Dim oldEvents As Boolean
    Dim oldScreenUpdating As Boolean

    On Error GoTo ErrHandler

    oldEvents = Application.EnableEvents
    oldScreenUpdating = Application.ScreenUpdating
    answer = MsgBox( _
        TextCatalog_Get(TXT_COMMON_RESET_PLANNING_CONFIRMATION, EventHistory_CurrentLanguage()), _
        vbQuestion + vbYesNo + vbDefaultButton2, _
        TextCatalog_Get(TXT_COMMON_RESET_PLANNING_LABEL, EventHistory_CurrentLanguage()))

    If answer <> vbYes Then Exit Sub

    Set ws = ThisWorkbook.Worksheets("WBS")
    Set tbl = ws.ListObjects("tbl_WBS")

    oldEvents = Application.EnableEvents
    oldScreenUpdating = Application.ScreenUpdating
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    ResetPlanning_PrepareEmptyWBS ws, tbl

CleanReset:
    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEvents

    Run_Planning_Update
    Exit Sub

ErrHandler:
    On Error Resume Next
    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEvents
    On Error GoTo 0

    WBSButtons_ShowConsoleError _
        "WBS.ERROR.RESET_PLANNING", _
        TextCatalog_Arguments("Details", Err.description)

End Sub

' Ramène la WBS à cinq lignes vides, retire contenus, notes et hyperliens, puis restaure formules et conditions de saisie.
Private Sub ResetPlanning_PrepareEmptyWBS( _
    ByVal ws As Worksheet, _
    ByVal tbl As ListObject)

    If ws Is Nothing Then Exit Sub
    If tbl Is Nothing Then Exit Sub

    Do While tbl.ListRows.count > RESET_PLANNING_EMPTY_WBS_ROWS
        tbl.ListRows(tbl.ListRows.count).Delete
    Loop

    Do While tbl.ListRows.count < RESET_PLANNING_EMPTY_WBS_ROWS
        tbl.ListRows.Add
    Loop

    If Not tbl.DataBodyRange Is Nothing Then
        tbl.DataBodyRange.ClearContents
        tbl.DataBodyRange.ClearComments
        tbl.DataBodyRange.ClearHyperlinks
        RestoreWBSFormulaColumns tbl
        ResetPlanning_ApplyWBSInputSetup tbl
    End If

End Sub

' Réinstalle les listes de validation localisées et les formats des colonnes sur la table WBS préparée.
Private Sub ResetPlanning_ApplyWBSInputSetup(ByVal tbl As ListObject)

    If tbl Is Nothing Then Exit Sub
    If tbl.DataBodyRange Is Nothing Then Exit Sub

    WBS_ApplyLocalizedInputValidations tbl
    ResetPlanning_ApplyWBSFormats tbl

End Sub

' Pose les listes et messages d'aide de type de tâche, synthèse et calendrier dans la langue WBS courante.
Private Sub WBS_ApplyLocalizedInputValidations(ByVal tbl As ListObject)

    If tbl Is Nothing Then Exit Sub
    If tbl.DataBodyRange Is Nothing Then Exit Sub

    ResetPlanning_ApplyListValidation tbl, VTS_COL_TASK_TYPE, _
        TextCatalog_Get("WBS.VALIDATION.TASK_TYPE.LIST", WBS_CurrentLanguage()), _
        TextCatalog_Get("WBS.VALIDATION.TASK_TYPE.INPUT_TITLE", WBS_CurrentLanguage()), _
        TextCatalog_Get("WBS.VALIDATION.TASK_TYPE.INPUT_MESSAGE", WBS_CurrentLanguage()), _
        TextCatalog_Get("WBS.VALIDATION.TASK_TYPE.ERROR_TITLE", WBS_CurrentLanguage()), _
        TextCatalog_Get("WBS.VALIDATION.TASK_TYPE.ERROR_MESSAGE", WBS_CurrentLanguage())

    ResetPlanning_ApplyListValidation tbl, VTS_COL_S, _
        TextCatalog_Get("WBS.VALIDATION.SUMMARY.LIST", WBS_CurrentLanguage()), _
        TextCatalog_Get("WBS.VALIDATION.SUMMARY.INPUT_TITLE", WBS_CurrentLanguage()), _
        TextCatalog_Get("WBS.VALIDATION.SUMMARY.INPUT_MESSAGE", WBS_CurrentLanguage()), _
        TextCatalog_Get("WBS.VALIDATION.SUMMARY.ERROR_TITLE", WBS_CurrentLanguage()), _
        TextCatalog_Get("WBS.VALIDATION.SUMMARY.ERROR_MESSAGE", WBS_CurrentLanguage())

    ResetPlanning_ApplyListValidation tbl, VTS_COL_CAL, _
        TextCatalog_Get("WBS.VALIDATION.CALENDAR.LIST", WBS_CurrentLanguage()), _
        TextCatalog_Get("WBS.VALIDATION.CALENDAR.INPUT_TITLE", WBS_CurrentLanguage()), _
        TextCatalog_Get("WBS.VALIDATION.CALENDAR.INPUT_MESSAGE", WBS_CurrentLanguage()), _
        TextCatalog_Get("WBS.VALIDATION.CALENDAR.ERROR_TITLE", WBS_CurrentLanguage()), _
        TextCatalog_Get("WBS.VALIDATION.CALENDAR.ERROR_MESSAGE", WBS_CurrentLanguage())

End Sub

' Remplace la validation d'une colonne par la liste fournie, sans alerte Excel visible : le traitement des changements WBS reste chargé de rejeter les saisies invalides.
Private Sub ResetPlanning_ApplyListValidation( _
    ByVal tbl As ListObject, _
    ByVal columnKey As String, _
    ByVal listFormula As String, _
    ByVal inputTitle As String, _
    ByVal inputMessage As String, _
    ByVal errorTitle As String, _
    ByVal errorMessage As String)

    Dim rng As Range

    If Not WBS_TableHasSchemaColumn(tbl, columnKey) Then Exit Sub
    Set rng = SchemaListColumn(tbl, VTS_TABLE_WBS, columnKey).DataBodyRange
    If rng Is Nothing Then Exit Sub

    rng.numberFormat = "@"
    With rng.validation
        .Delete
        .Add Type:=xlValidateList, _
             AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, _
             Formula1:=listFormula
        .IgnoreBlank = True
        .InCellDropdown = True
        .inputTitle = inputTitle
        .inputMessage = inputMessage
        .errorTitle = errorTitle
        .errorMessage = errorMessage
        .ShowInput = True
        ' The WBS change owner rejects invalid inputs through the house console.
        .ShowError = False
    End With

End Sub

' Rétablit les formats de texte, d'identifiants, de durées et de dates configurées sur les colonnes WBS présentes.
Private Sub ResetPlanning_ApplyWBSFormats(ByVal tbl As ListObject)

    Dim dateFormat As String

    dateFormat = Settings_GetDateNumberFormat()

    If WBS_TableHasSchemaColumn(tbl, VTS_COL_WBS) Then SchemaListColumn(tbl, VTS_TABLE_WBS, VTS_COL_WBS).DataBodyRange.numberFormat = "@"
    If WBS_TableHasSchemaColumn(tbl, VTS_COL_ID) Then SchemaListColumn(tbl, VTS_TABLE_WBS, VTS_COL_ID).DataBodyRange.numberFormat = "0"
    If WBS_TableHasSchemaColumn(tbl, VTS_COL_BASELINE_START) Then SchemaListColumn(tbl, VTS_TABLE_WBS, VTS_COL_BASELINE_START).DataBodyRange.numberFormat = dateFormat
    If WBS_TableHasSchemaColumn(tbl, VTS_COL_BASELINE_FINISH) Then SchemaListColumn(tbl, VTS_TABLE_WBS, VTS_COL_BASELINE_FINISH).DataBodyRange.numberFormat = dateFormat
    If WBS_TableHasSchemaColumn(tbl, VTS_COL_ACTUAL_START) Then SchemaListColumn(tbl, VTS_TABLE_WBS, VTS_COL_ACTUAL_START).DataBodyRange.numberFormat = dateFormat
    If WBS_TableHasSchemaColumn(tbl, VTS_COL_ACTUAL_FINISH) Then SchemaListColumn(tbl, VTS_TABLE_WBS, VTS_COL_ACTUAL_FINISH).DataBodyRange.numberFormat = dateFormat
    If WBS_TableHasSchemaColumn(tbl, VTS_COL_FORECAST_START) Then SchemaListColumn(tbl, VTS_TABLE_WBS, VTS_COL_FORECAST_START).DataBodyRange.numberFormat = dateFormat
    If WBS_TableHasSchemaColumn(tbl, VTS_COL_FORECAST_FINISH) Then SchemaListColumn(tbl, VTS_TABLE_WBS, VTS_COL_FORECAST_FINISH).DataBodyRange.numberFormat = dateFormat
    If WBS_TableHasSchemaColumn(tbl, VTS_COL_BASELINE_DURATION) Then SchemaListColumn(tbl, VTS_TABLE_WBS, VTS_COL_BASELINE_DURATION).DataBodyRange.numberFormat = "0"
    If WBS_TableHasSchemaColumn(tbl, VTS_COL_ACTUAL_DURATION) Then SchemaListColumn(tbl, VTS_TABLE_WBS, VTS_COL_ACTUAL_DURATION).DataBodyRange.numberFormat = "0"
    If WBS_TableHasSchemaColumn(tbl, VTS_COL_CALCULATED_DURATION) Then SchemaListColumn(tbl, VTS_TABLE_WBS, VTS_COL_CALCULATED_DURATION).DataBodyRange.numberFormat = "0"

End Sub

' Prépare le guide d'aide sur la feuille WBS en utilisant son schéma et la langue enregistrée.
Public Sub WBS_EnsureOnboardingGuide()

    Dim ws As Worksheet

    Set ws = ThisWorkbook.Worksheets("WBS")
    Ensure_WBS_Onboarding_Guide ws

End Sub

' Vérifie les colonnes et la place du guide, corrige sa structure si nécessaire puis applique son contenu localisé. Encadre aussi le renommage de l'ancienne colonne Package et sa restitution en cas d'échec.
Private Sub Ensure_WBS_Onboarding_Guide( _
    ByVal ws As Worksheet, _
    Optional ByVal applyLocalizedContent As Boolean = True)

    Dim tbl As ListObject
    Dim statuses As Object
    Dim key As Variant
    Dim missingColumns As String
    Dim headerRow As Long
    Dim firstDataRow As Long
    Dim oldEvents As Boolean
    Dim oldScreenUpdating As Boolean
    Dim renamedLegacyProjectColumn As Boolean
    Dim structureNeedsMutation As Boolean
    Dim errorNumber As Long
    Dim errorSource As String
    Dim errorDescription As String

    If ws Is Nothing Then Exit Sub

    oldEvents = Application.EnableEvents
    oldScreenUpdating = Application.ScreenUpdating
    On Error GoTo ErrHandler

    Set tbl = ws.ListObjects("tbl_WBS")
    Set statuses = WBS_Onboarding_BuildStatusMap()

    If WBS_TableHasSchemaColumn(tbl, VTS_COL_PROJECT) And WBS_TableHasPhysicalColumn(tbl, "Package") Then
        Err.Raise vbObjectError + 2329, "Ensure_WBS_Onboarding_Guide", _
            PlanningMessageText_Format("WBS.ERROR.AMBIGUOUS_SCHEMA")
    End If

    For Each key In statuses.keys
        If Not WBS_TableHasSchemaColumn(tbl, CStr(key)) Then
            If CStr(key) <> VTS_COL_PROJECT Or Not WBS_TableHasPhysicalColumn(tbl, "Package") Then
                If missingColumns <> "" Then missingColumns = missingColumns & ", "
                missingColumns = missingColumns & CStr(key)
            End If
        End If
    Next key

    If missingColumns <> "" Then
        Err.Raise vbObjectError + 2330, "Ensure_WBS_Onboarding_Guide", _
            PlanningMessageText_Format("WBS.ERROR.MISSING_CANONICAL_COLUMNS", _
                TextCatalog_Arguments("Columns", missingColumns), TextCatalog_Arguments("Columns", missingColumns))
    End If

    headerRow = tbl.HeaderRowRange.row
    If headerRow <= 1 Then
        Err.Raise vbObjectError + 2331, "Ensure_WBS_Onboarding_Guide", _
            PlanningMessageText_Format("WBS.ERROR.NO_ONBOARDING_ROW")
    End If

    structureNeedsMutation = Not WBS_TableHasSchemaColumn(tbl, VTS_COL_PROJECT)

    If Not structureNeedsMutation Then
        structureNeedsMutation = Not WBS_Onboarding_StructureIsCurrent(ws, tbl, statuses)
    End If

    If structureNeedsMutation Then
        Application.EnableEvents = False
        Application.ScreenUpdating = False

        If Not WBS_TableHasSchemaColumn(tbl, VTS_COL_PROJECT) Then
            tbl.ListColumns("Package").name = SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_PROJECT)
            renamedLegacyProjectColumn = True
        End If

        Set tbl = ws.ListObjects("tbl_WBS")
        WBS_Onboarding_ApplyStructure ws, tbl, statuses
        gWBSOnboardingStructuralMutationCount = _
            gWBSOnboardingStructuralMutationCount + 1
    End If

    If Not tbl.DataBodyRange Is Nothing Then
        firstDataRow = tbl.DataBodyRange.row
        If firstDataRow <> tbl.HeaderRowRange.row + 1 Then
            Err.Raise vbObjectError + 2333, "Ensure_WBS_Onboarding_Guide", _
                PlanningMessageText_Format("WBS.ERROR.UNEXPECTED_FIRST_DATA_ROW", _
                    TextCatalog_Arguments("Row", CStr(firstDataRow)), TextCatalog_Arguments("Row", CStr(firstDataRow)))
        End If
    End If

    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEvents

    If applyLocalizedContent Then
        WBS_SetLanguage Settings_GetOwnerLanguage("WBS")
        WBS_Onboarding_ApplyLocalizedContent ws, tbl
    End If
    Exit Sub

ErrHandler:
    errorNumber = Err.number
    errorSource = Err.source
    errorDescription = Err.description

    On Error Resume Next
    Application.EnableEvents = False
    If renamedLegacyProjectColumn Then
        Set tbl = ws.ListObjects("tbl_WBS")
        If WBS_TableHasSchemaColumn(tbl, VTS_COL_PROJECT) Then SchemaListColumn(tbl, VTS_TABLE_WBS, VTS_COL_PROJECT).name = "Package"
    End If
    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEvents
    On Error GoTo 0

    Err.Raise errorNumber, errorSource, errorDescription

End Sub

' Désigne la ligne immédiatement au-dessus des en-têtes pour l'aide de saisie et refuse une table sans place disponible.
Private Function WBS_OnboardingHelpRow(ByVal tbl As ListObject) As Long

    If tbl Is Nothing Then
        Err.Raise vbObjectError + 2334, "WBS_OnboardingHelpRow", _
            PlanningMessageText_Format("WBS.ERROR.INVALID_ONBOARDING_ROW")
    End If
    If tbl.HeaderRowRange.row <= 1 Then
        Err.Raise vbObjectError + 2334, "WBS_OnboardingHelpRow", _
            PlanningMessageText_Format("WBS.ERROR.INVALID_ONBOARDING_ROW")
    End If
    WBS_OnboardingHelpRow = tbl.HeaderRowRange.row - 1

End Function


' Outil de test explicite : renvoie sous forme de texte le résultat du contrôle de structure et de mise en forme du guide WBS.
Public Function WBS_OnboardingHarness_CheckStructure() As String
    Dim ws As Worksheet
    Dim tbl As ListObject

    Set ws = ThisWorkbook.Worksheets("WBS")
    Set tbl = ws.ListObjects("tbl_WBS")
    WBS_OnboardingHarness_CheckStructure = CStr( _
        WBS_Onboarding_StructureIsCurrent(ws, tbl, WBS_Onboarding_BuildStatusMap()))
End Function


' Outil de test explicite : choisit la langue de vérification et contrôle les libellés et commentaires du guide sans les réécrire.
Public Function WBS_OnboardingHarness_CheckLocalized( _
    Optional ByVal languageCode As String = "") As String
    Dim ws As Worksheet
    Dim tbl As ListObject

    Set ws = ThisWorkbook.Worksheets("WBS")
    Set tbl = ws.ListObjects("tbl_WBS")
    If Trim$(languageCode) <> "" Then
        WBS_SetLanguage languageCode
    Else
        WBS_SetLanguage Settings_GetOwnerLanguage("WBS")
    End If
    WBS_OnboardingHarness_CheckLocalized = CStr( _
        WBS_Onboarding_LocalizedContentIsCurrent(ws, tbl))
End Function


' Outil de test explicite : applique le contenu du guide dans la langue enregistrée et renvoie PASS si l'appel se termine, sans contrôle indépendant après écriture.
Public Function WBS_OnboardingHarness_ApplyLocalized() As String
    Dim ws As Worksheet
    Dim tbl As ListObject

    Set ws = ThisWorkbook.Worksheets("WBS")
    Set tbl = ws.ListObjects("tbl_WBS")
    WBS_SetLanguage Settings_GetOwnerLanguage("WBS")
    WBS_Onboarding_ApplyLocalizedContent ws, tbl
    WBS_OnboardingHarness_ApplyLocalized = "PASS"
End Function

' Contrôle la position des premières données et les attributs physiques attendus de la ligne d'aide ; ne vérifie pas ses textes.
Private Function WBS_Onboarding_StructureIsCurrent( _
    ByVal ws As Worksheet, _
    ByVal tbl As ListObject, _
    ByVal statuses As Object) As Boolean

    Dim key As Variant
    Dim cell As Range


    On Error GoTo NotCurrent

    If ws Is Nothing Or tbl Is Nothing Or statuses Is Nothing Then Exit Function
    If tbl.HeaderRowRange.row <= 1 Then Exit Function
    If Not tbl.DataBodyRange Is Nothing Then
        If tbl.DataBodyRange.row <> tbl.HeaderRowRange.row + 1 Then Exit Function
    End If
    If Abs(CDbl(ws.rows(WBS_OnboardingHelpRow(tbl)).rowHeight) - _
        WBS_ONBOARDING_ROW_HEIGHT) > 0.05 Then Exit Function

    For Each key In statuses.keys
        Set cell = ws.cells(WBS_OnboardingHelpRow(tbl), _
            SchemaListColumn(tbl, VTS_TABLE_WBS, CStr(key)).Range.column)


        If CStr(cell.font.name) <> WBS_ONBOARDING_FONT_NAME Then Exit Function
        If Abs(CDbl(cell.font.size) - WBS_ONBOARDING_FONT_SIZE) > 0.01 Then Exit Function
        If Not CBool(cell.font.bold) Then Exit Function
        If CBool(cell.font.italic) Then Exit Function
        If cell.Interior.Pattern <> xlSolid Then Exit Function
        If cell.Interior.color <> RGB(255, 255, 255) Then Exit Function
        If cell.HorizontalAlignment <> xlCenter Then Exit Function
        If cell.VerticalAlignment <> xlCenter Then Exit Function
        If Not CBool(cell.WrapText) Then Exit Function
        If CBool(cell.ShrinkToFit) Then Exit Function
        If cell.Borders(xlEdgeBottom).LineStyle <> xlContinuous Then Exit Function
        If cell.Borders(xlEdgeBottom).color <> RGB(0, 0, 0) Then Exit Function
        If cell.Borders(xlEdgeBottom).weight <> xlThin Then Exit Function


    Next key

    WBS_Onboarding_StructureIsCurrent = True
    Exit Function

NotCurrent:
    WBS_Onboarding_StructureIsCurrent = False

End Function

' Réinitialise la ligne d'aide au-dessus de la table, applique sa présentation et écrit les statuts des colonnes.
Private Sub WBS_Onboarding_ApplyStructure( _
    ByVal ws As Worksheet, _
    ByVal tbl As ListObject, _
    ByVal statuses As Object)

    Dim helpRange As Range
    Dim key As Variant
    Dim cell As Range

    Set helpRange = ws.Range( _
        ws.cells(WBS_OnboardingHelpRow(tbl), tbl.Range.column), _
        ws.cells(WBS_OnboardingHelpRow(tbl), _
            tbl.Range.column + tbl.ListColumns.count - 1))

    helpRange.ClearContents
    With helpRange
        .font.name = WBS_ONBOARDING_FONT_NAME
        .font.size = WBS_ONBOARDING_FONT_SIZE
        .font.bold = True
        .font.italic = False
        .font.color = RGB(0, 0, 0)
        .Interior.Pattern = xlSolid
        .Interior.color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
        .ShrinkToFit = False
        With .Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .color = RGB(0, 0, 0)
            .weight = xlThin
        End With
    End With

    ws.rows(WBS_OnboardingHelpRow(tbl)).rowHeight = WBS_ONBOARDING_ROW_HEIGHT

    For Each key In statuses.keys
        Set cell = ws.cells(WBS_OnboardingHelpRow(tbl), _
            SchemaListColumn(tbl, VTS_TABLE_WBS, CStr(key)).Range.column)
        cell.value = CStr(statuses(key))
        WBS_Onboarding_FormatStatusCell cell
    Next key

End Sub

' Actualise statuts, commentaires d'aide et note de démarrage dans la langue WBS, tout en retirant les commentaires des en-têtes et en restaurant l'état des événements.
Private Sub WBS_Onboarding_ApplyLocalizedContent( _
    ByVal ws As Worksheet, _
    Optional ByVal tbl As ListObject = Nothing)

    Dim comments As Object
    Dim statuses As Object
    Dim key As Variant
    Dim statusCell As Range
    Dim automaticColumns As Range
    Dim listColumn As listColumn
    Dim helpCell As Range
    Dim headerCell As Range
    Dim localizedPair As Variant
    Dim expectedText As String
    Dim actualText As String
    Dim hasThreadedComment As Boolean
    Dim threadedCommentsSupported As Boolean
    Dim languageIndex As Long
    Dim columnKeys As Variant
    Dim oldEvents As Boolean
    Dim oldScreenUpdating As Boolean
    Dim errorNumber As Long
    Dim errorSource As String
    Dim errorDescription As String

    If ws Is Nothing Then Exit Sub

    oldEvents = Application.EnableEvents
    oldScreenUpdating = Application.ScreenUpdating
    On Error GoTo ErrHandler

    If tbl Is Nothing Then Set tbl = ws.ListObjects("tbl_WBS")
    Set comments = WBS_Onboarding_BuildHelpCommentMap()
    Set statuses = WBS_Onboarding_BuildStatusMap()
    threadedCommentsSupported = ExcelCompatibility_SupportsThreadedComments()
    languageIndex = IIf(WBS_CurrentLanguage() = "FR", 0, 1)
    columnKeys = SchemaColumnKeys(VTS_TABLE_WBS)

    Application.EnableEvents = False
    Application.ScreenUpdating = False
    gWBSOnboardingLocalizedRebuildCount = _
        gWBSOnboardingLocalizedRebuildCount + 1

    For Each key In statuses.keys
        Set statusCell = ws.cells(WBS_OnboardingHelpRow(tbl), _
            SchemaListColumn(tbl, VTS_TABLE_WBS, CStr(key)).Range.column)
        If CStr(statusCell.Value2) <> CStr(statuses(key)) Then
            statusCell.value = CStr(statuses(key))
        End If
        WBS_Onboarding_FormatStatusCell statusCell
    Next key
    WBS_Onboarding_ApplyReadOnlyStyle tbl

    For Each key In columnKeys
        Set listColumn = SchemaListColumn(tbl, VTS_TABLE_WBS, CStr(key))
        Set helpCell = ws.cells(WBS_OnboardingHelpRow(tbl), listColumn.Range.column)
        Set headerCell = listColumn.Range.cells(1, 1)

        If WBS_Onboarding_CellHasAnyComment(headerCell) Then
            WBS_Onboarding_ClearCellComments headerCell
        End If

        If comments.exists(CStr(key)) Then
            localizedPair = comments(CStr(key))
            expectedText = CStr(localizedPair(languageIndex))
            WBS_Onboarding_ApplyHelpCell helpCell, expectedText
        ElseIf WBS_Onboarding_CellHasAnyComment(helpCell) Then
            WBS_Onboarding_ClearCellComments helpCell
        End If
    Next key

    WBS_Onboarding_WriteQuickStart ws

    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEvents
    Exit Sub

ErrHandler:
    errorNumber = Err.number
    errorSource = Err.source
    errorDescription = Err.description

    On Error Resume Next
    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEvents
    On Error GoTo 0

    Err.Raise errorNumber, errorSource, errorDescription

End Sub

' Vérifie les statuts, les couleurs, la note de démarrage et les commentaires attendus selon la langue et les capacités d'Excel.
Private Function WBS_Onboarding_LocalizedContentIsCurrent( _
    ByVal ws As Worksheet, _
    Optional ByVal tbl As ListObject = Nothing) As Boolean

    Dim comments As Object
    Dim statuses As Object
    Dim key As Variant
    Dim statusCell As Range
    Dim requiredFont As font
    Dim suffixFont As font
    Dim requiredLabel As String
    Dim listColumn As listColumn
    Dim helpCell As Range
    Dim headerCell As Range
    Dim noteArea As Range
    Dim localizedPair As Variant
    Dim expectedText As String
    Dim actualText As String
    Dim hasThreadedComment As Boolean
    Dim threadedCommentsSupported As Boolean
    Dim languageIndex As Long
    Dim columnKeys As Variant

    gWBSOnboardingLocalizedCheckCount = _
        gWBSOnboardingLocalizedCheckCount + 1

    On Error GoTo NotCurrent
    If ws Is Nothing Then Exit Function
    If tbl Is Nothing Then Set tbl = ws.ListObjects("tbl_WBS")

    Set comments = WBS_Onboarding_BuildHelpCommentMap()
    Set statuses = WBS_Onboarding_BuildStatusMap()
    threadedCommentsSupported = ExcelCompatibility_SupportsThreadedComments()
    requiredLabel = WBS_Onboarding_RequiredLabel()
    If comments.count <> 37 Then Exit Function
    If Not comments.exists(VTS_COL_PROJECT) Then Exit Function
    If Not comments.exists(VTS_COL_LONGEST_PATH) Then Exit Function
    If Not comments.exists(VTS_COL_LONGEST_PATH_REX) Then Exit Function
    If Not comments.exists(VTS_COL_DEADLINE_FLOAT) Then Exit Function

    languageIndex = IIf(WBS_CurrentLanguage() = "FR", 0, 1)
    columnKeys = SchemaColumnKeys(VTS_TABLE_WBS)
    Set noteArea = ws.Range("O1:R2")

    If Not CBool(noteArea.MergeCells) Then Exit Function
    If ws.Range("O1").MergeArea.address(False, False) <> "O1:R2" Then Exit Function
    If WBS_Onboarding_NormalizeComparisonText(CStr(ws.Range("O1").Value2)) <> _
        WBS_Onboarding_NormalizeComparisonText(WBS_Onboarding_QuickStartText()) Then Exit Function
    If noteArea.HorizontalAlignment <> xlLeft Then Exit Function
    If noteArea.VerticalAlignment <> xlTop Then Exit Function
    If Not CBool(noteArea.WrapText) Then Exit Function

    For Each key In statuses.keys
        Set statusCell = ws.cells(WBS_OnboardingHelpRow(tbl), _
            SchemaListColumn(tbl, VTS_TABLE_WBS, CStr(key)).Range.column)
        actualText = CStr(statusCell.Value2)
        If actualText <> CStr(statuses(key)) Then Exit Function

        If left$(actualText, Len(requiredLabel)) = requiredLabel Then
            Set requiredFont = statusCell.characters(1, Len(requiredLabel)).font
            If requiredFont.color <> RGB(192, 0, 0) Then Exit Function
            If Not CBool(requiredFont.bold) Then Exit Function

            If Len(actualText) > Len(requiredLabel) Then
                Set suffixFont = statusCell.characters( _
                    Len(requiredLabel) + 1, _
                    Len(actualText) - Len(requiredLabel)).font
                If suffixFont.color <> RGB(0, 0, 0) Then Exit Function
            End If
        ElseIf statusCell.font.color <> RGB(0, 0, 0) Then
            Exit Function
        End If
    Next key

    For Each key In columnKeys
        Set listColumn = SchemaListColumn(tbl, VTS_TABLE_WBS, CStr(key))
        Set helpCell = ws.cells(WBS_OnboardingHelpRow(tbl), listColumn.Range.column)
        Set headerCell = listColumn.Range.cells(1, 1)

        If WBS_Onboarding_CellHasAnyComment(headerCell) Then Exit Function

        If threadedCommentsSupported Then
            If WBS_Onboarding_CellHasLegacyComment(helpCell) Then Exit Function
            actualText = WBS_Onboarding_ThreadedCommentText( _
                helpCell, hasThreadedComment)
        Else
            actualText = WBS_Onboarding_LegacyCommentText( _
                helpCell, hasThreadedComment)
        End If

        If comments.exists(CStr(key)) Then
            If Not hasThreadedComment Then Exit Function
            localizedPair = comments(CStr(key))
            expectedText = CStr(localizedPair(languageIndex))
            If WBS_Onboarding_NormalizeComparisonText(actualText) <> _
                WBS_Onboarding_NormalizeComparisonText(expectedText) Then Exit Function
        ElseIf hasThreadedComment Then
            Exit Function
        End If
    Next key

    WBS_Onboarding_LocalizedContentIsCurrent = True
    Exit Function

NotCurrent:
    WBS_Onboarding_LocalizedContentIsCurrent = False

End Function


' Réunit les colonnes annoncées comme calculées et délègue leur distinction visuelle au service des en-têtes ; ne crée pas elle-même une protection de saisie.
Private Sub WBS_Onboarding_ApplyReadOnlyStyle(ByVal tbl As ListObject)
    Dim statuses As Object, key As Variant, automaticColumns As Range
    Set statuses = WBS_Onboarding_BuildStatusMap()
    For Each key In statuses.keys
        If CStr(statuses(key)) = TextCatalog_Get("WBS.ONBOARDING.CALCULATED", WBS_CurrentLanguage()) Then
            If automaticColumns Is Nothing Then
                Set automaticColumns = SchemaListColumn(tbl, VTS_TABLE_WBS, CStr(key)).Range
            Else
                Set automaticColumns = Application.Union(automaticColumns, SchemaListColumn(tbl, VTS_TABLE_WBS, CStr(key)).Range)
            End If
        End If
    Next key
    VisibleHeaders_ApplyReadOnlyStyle tbl, automaticColumns
End Sub

' Récupère dans le catalogue la note de démarrage correspondant à la langue WBS.
Private Function WBS_Onboarding_QuickStartText() As String

    WBS_Onboarding_QuickStartText = TextCatalog_Get("WBS.ONBOARDING.QUICK_START", WBS_CurrentLanguage())

End Function

' Uniformise les sauts de ligne pour comparer les aides sans considérer leur encodage de fin de ligne comme une différence.
Private Function WBS_Onboarding_NormalizeComparisonText( _
    ByVal value As String) As String

    value = Replace(value, vbCrLf, vbLf)
    value = Replace(value, vbCr, vbLf)
    WBS_Onboarding_NormalizeComparisonText = value

End Function

' Détecte une note Excel classique sur une cellule sans échouer si elle est absente.
Private Function WBS_Onboarding_CellHasLegacyComment( _
    ByVal cell As Range) As Boolean

    Dim legacyComment As Object

    On Error Resume Next
    Set legacyComment = cell.comment
    On Error GoTo 0
    WBS_Onboarding_CellHasLegacyComment = Not legacyComment Is Nothing

End Function

' Lit le texte d'une note classique et distingue explicitement son absence d'un texte vide.
Private Function WBS_Onboarding_LegacyCommentText( _
    ByVal cell As Range, _
    ByRef commentExists As Boolean) As String

    Dim legacyComment As Object

    commentExists = False
    On Error Resume Next
    Set legacyComment = cell.comment
    On Error GoTo 0
    If legacyComment Is Nothing Then Exit Function

    commentExists = True
    WBS_Onboarding_LegacyCommentText = CStr( _
        CallByName(legacyComment, "Text", VbMethod))

End Function

' Lit un commentaire moderne seulement si Excel le prend en charge et comptabilise cette lecture pour les mesures du guide.
Public Function WBS_Onboarding_ThreadedCommentText( _
    ByVal cell As Range, _
    ByRef commentExists As Boolean) As String

    Dim threadedComment As Object

    commentExists = False
    If Not ExcelCompatibility_SupportsThreadedComments() Then Exit Function

    gWBSOnboardingThreadedReadCount = gWBSOnboardingThreadedReadCount + 1
    On Error Resume Next
    Set threadedComment = cell.CommentThreaded
    On Error GoTo 0

    If threadedComment Is Nothing Then Exit Function
    commentExists = True
    WBS_Onboarding_ThreadedCommentText = CStr( _
        CallByName(threadedComment, "Text", VbMethod))

End Function

' Détecte indifféremment une note classique ou un commentaire moderne avant nettoyage ou validation du guide.
Private Function WBS_Onboarding_CellHasAnyComment( _
    ByVal cell As Range) As Boolean

    Dim hasThreadedComment As Boolean
    Dim ignoredText As String

    ignoredText = WBS_Onboarding_ThreadedCommentText(cell, hasThreadedComment)
    WBS_Onboarding_CellHasAnyComment = _
        hasThreadedComment Or WBS_Onboarding_CellHasLegacyComment(cell)

End Function

' Retire les notes classiques et, si disponibles, les commentaires modernes d'une cellule, en comptabilisant les suppressions modernes.
Public Sub WBS_Onboarding_ClearCellComments(ByVal cell As Range)

    Dim legacyComment As Object
    Dim threadedComment As Object

    On Error Resume Next
    Set legacyComment = cell.comment
    If Not legacyComment Is Nothing Then legacyComment.Delete
    If ExcelCompatibility_SupportsThreadedComments() Then
        Set threadedComment = cell.CommentThreaded
        If Not threadedComment Is Nothing Then
            gWBSOnboardingThreadedClearCount = gWBSOnboardingThreadedClearCount + 1
            CallByName threadedComment, "Delete", VbMethod
        End If
    End If
    On Error GoTo 0

End Sub

' Ajoute une aide sous forme de commentaire moderne si cette capacité existe dans Excel, et compte l'opération.
Public Sub WBS_Onboarding_AddThreadedComment( _
    ByVal cell As Range, _
    ByVal commentText As String)

    If Not ExcelCompatibility_SupportsThreadedComments() Then Exit Sub

    gWBSOnboardingThreadedAddCount = gWBSOnboardingThreadedAddCount + 1
    CallByName cell, "AddCommentThreaded", VbMethod, commentText

End Sub

' Conserve une aide déjà conforme, actualise un commentaire moderne ou remplace le commentaire par le type compatible avec Excel. En cas d'échec, précise la cellule et l'étape concernées.
Public Sub WBS_Onboarding_ApplyHelpCell(ByVal cell As Range, ByVal text As String, Optional ByVal titleLength As Long = 0)
    Dim actual As String, exists As Boolean, modern As Boolean
    Dim phase As String
    On Error GoTo Failed
    phase = "read"
    modern = ExcelCompatibility_SupportsThreadedComments()
    If modern Then
        actual = WBS_Onboarding_ThreadedCommentText(cell, exists)
        If exists And cell.comment Is Nothing Then
            If WBS_Onboarding_NormalizeComparisonText(actual) = WBS_Onboarding_NormalizeComparisonText(text) Then Exit Sub
            phase = "update text"
            CallByName cell.CommentThreaded, "Text", VbMethod, text, 1, True
            Exit Sub
        End If
    Else
        actual = WBS_Onboarding_LegacyCommentText(cell, exists)
        If exists Then
            If WBS_Onboarding_NormalizeComparisonText(actual) = WBS_Onboarding_NormalizeComparisonText(text) And cell.comment.Author = "ProjectEngine" Then Exit Sub
        End If
    End If
    phase = "clear"
    WBS_Onboarding_ClearCellComments cell
    phase = "add"
    If modern Then
        WBS_Onboarding_AddThreadedComment cell, text
    Else
        WBS_Onboarding_AddLegacyComment cell, text, True
        With cell.comment.shape
            .width = 360: .height = 200
            .fill.ForeColor.RGB = RGB(255, 255, 225)
            .TextFrame.characters.font.size = 10
            If titleLength > 0 Then .TextFrame.characters(1, titleLength).font.bold = True
        End With
    End If
    Exit Sub
Failed:
    Err.Raise Err.number, "WBS_Onboarding_ApplyHelpCell", cell.address & ": " & phase & ": " & Err.description
End Sub


' Ajoute une note classique éventuellement signée ProjectEngine, puis restaure le nom d'utilisateur Excel même si l'ajout échoue.
Public Sub WBS_Onboarding_AddLegacyComment( _
    ByVal cell As Range, _
    ByVal commentText As String, _
    Optional ByVal anonymous As Boolean = True)

    Dim oldUser As String, errorNumber As Long, description As String
    oldUser = Application.UserName
    On Error GoTo Failed
    If anonymous Then Application.UserName = "ProjectEngine"
    cell.AddComment commentText
CleanExit:
    If anonymous Then Application.UserName = oldUser
    If errorNumber <> 0 Then On Error GoTo 0: Err.Raise errorNumber, "WBS_Onboarding_AddLegacyComment", description
    Exit Sub
Failed:
    errorNumber = Err.number: description = Err.description
    Resume CleanExit

End Sub

' Associe à chaque colonne du schéma, sauf le calendrier, ses textes d'aide français et anglais issus du catalogue WBS.
Private Function WBS_Onboarding_BuildHelpCommentMap() As Object

    Dim comments As Object
    Dim columnKeys As Variant
    Dim columnKey As Variant

    Set comments = CreateObject("Scripting.Dictionary")
    comments.CompareMode = vbTextCompare
    columnKeys = SchemaColumnKeys(VTS_TABLE_WBS)

    For Each columnKey In columnKeys
        If CStr(columnKey) <> VTS_COL_CAL Then
            comments(CStr(columnKey)) = Array( _
                TextCatalogWBS_TutorialText(CStr(columnKey), TEXT_LANGUAGE_FR), _
                TextCatalogWBS_TutorialText(CStr(columnKey), TEXT_LANGUAGE_EN))
        End If
    Next columnKey

    Set WBS_Onboarding_BuildHelpCommentMap = comments

End Function

' Définit les repères obligatoire, facultatif ou calculé de chaque colonne WBS avec les suffixes métier affichés dans le guide.
Private Function WBS_Onboarding_BuildStatusMap() As Object

    Dim statuses As Object
    Dim requiredLabel As String
    Dim optionalLabel As String
    Dim calculatedLabel As String

    requiredLabel = WBS_Onboarding_RequiredLabel()
    optionalLabel = TextCatalog_Get("WBS.ONBOARDING.OPTIONAL", WBS_CurrentLanguage())
    calculatedLabel = TextCatalog_Get("WBS.ONBOARDING.CALCULATED", WBS_CurrentLanguage())

    Set statuses = CreateObject("Scripting.Dictionary")
    statuses.CompareMode = vbTextCompare

    statuses.Add VTS_COL_ID, requiredLabel
    statuses.Add VTS_COL_WBS, requiredLabel
    statuses.Add VTS_COL_TASK_NAME, requiredLabel
    statuses.Add VTS_COL_TASK_DESCRIPTION, optionalLabel
    statuses.Add VTS_COL_DISCIPLINE, optionalLabel
    statuses.Add VTS_COL_SUPPLIER, optionalLabel
    statuses.Add VTS_COL_PROJECT, optionalLabel
    statuses.Add VTS_COL_CAL, optionalLabel
    statuses.Add VTS_COL_TASK_TYPE, optionalLabel
    statuses.Add VTS_COL_S, "O"
    statuses.Add VTS_COL_COMMENTS, optionalLabel
    statuses.Add VTS_COL_PREDECESSORS_WBS, requiredLabel & " G*"
    statuses.Add VTS_COL_WEIGHT_PERCENT, requiredLabel & " S"
    statuses.Add VTS_COL_PROGRESS_PERCENT, requiredLabel & " S"
    statuses.Add VTS_COL_BASELINE_START, requiredLabel & " G*"
    statuses.Add VTS_COL_BASELINE_DURATION, requiredLabel & " G*"
    statuses.Add VTS_COL_BASELINE_FINISH, calculatedLabel
    statuses.Add VTS_COL_ACTUAL_START, optionalLabel
    statuses.Add VTS_COL_ACTUAL_FINISH, optionalLabel
    statuses.Add VTS_COL_ACTUAL_DURATION, calculatedLabel
    statuses.Add VTS_COL_FORECAST_START, optionalLabel
    statuses.Add VTS_COL_FORECAST_FINISH, optionalLabel
    statuses.Add VTS_COL_CALCULATED_START, calculatedLabel
    statuses.Add VTS_COL_CALCULATED_FINISH, calculatedLabel
    statuses.Add VTS_COL_CALCULATED_DURATION, calculatedLabel
    statuses.Add VTS_COL_START_VARIANCE, calculatedLabel
    statuses.Add VTS_COL_FINISH_VARIANCE, calculatedLabel
    statuses.Add VTS_COL_DURATION_VARIANCE, calculatedLabel
    statuses.Add VTS_COL_DRIVING_LOGIC, calculatedLabel
    statuses.Add VTS_COL_CRITICAL_PATH, calculatedLabel
    statuses.Add VTS_COL_CRITICAL_PATH_REX, calculatedLabel
    statuses.Add VTS_COL_LONGEST_PATH, calculatedLabel
    statuses.Add VTS_COL_LONGEST_PATH_REX, calculatedLabel
    statuses.Add VTS_COL_TOTAL_FLOAT, calculatedLabel
    statuses.Add VTS_COL_FREE_FLOAT, calculatedLabel
    statuses.Add VTS_COL_TOTAL_FLOAT_REX, calculatedLabel
    statuses.Add VTS_COL_FREE_FLOAT_REX, calculatedLabel
    statuses.Add VTS_COL_DEADLINE_FLOAT, calculatedLabel

    Set WBS_Onboarding_BuildStatusMap = statuses

End Function

' Fournit le mot désignant une saisie obligatoire dans la langue WBS pour l'affichage et sa mise en évidence.
Private Function WBS_Onboarding_RequiredLabel() As String

    WBS_Onboarding_RequiredLabel = TextCatalog_Get("WBS.ONBOARDING.REQUIRED", WBS_CurrentLanguage())

End Function

' Met en rouge la mention obligatoire d'un statut tout en gardant son éventuel suffixe en noir.
Private Sub WBS_Onboarding_FormatStatusCell(ByVal cell As Range)

    Dim requiredStart As Long
    Dim requiredLabel As String

    If cell Is Nothing Then Exit Sub
    requiredLabel = WBS_Onboarding_RequiredLabel()

    cell.font.color = RGB(0, 0, 0)
    cell.font.bold = True

    requiredStart = InStr(1, CStr(cell.Value2), requiredLabel, vbTextCompare)
    If requiredStart > 0 Then
        With cell.characters(requiredStart, Len(requiredLabel)).font
            .color = RGB(192, 0, 0)
            .bold = True
        End With
    End If

End Sub

' Prépare la zone fusionnée O1:R2 et y actualise la note de démarrage, en évitant les réécritures de texte inutiles.
Private Sub WBS_Onboarding_WriteQuickStart(ByVal ws As Worksheet)

    Dim noteArea As Range
    Dim noteText As String
    Dim requiredLabel As String
    Dim requiredStart As Long
    Dim textChanged As Boolean

    Set noteArea = ws.Range("O1:R2")
    noteText = WBS_Onboarding_QuickStartText()

    requiredLabel = WBS_Onboarding_RequiredLabel()

    If Not CBool(noteArea.MergeCells) Or _
        ws.Range("O1").MergeArea.address(False, False) <> "O1:R2" Then
        noteArea.UnMerge
        noteArea.ClearContents
        noteArea.Merge
        textChanged = True
    End If

    If WBS_Onboarding_NormalizeComparisonText(CStr(ws.Range("O1").Value2)) <> _
        WBS_Onboarding_NormalizeComparisonText(noteText) Then
        noteArea.value = noteText
        textChanged = True
    End If

    If noteArea.HorizontalAlignment <> xlLeft Then _
        noteArea.HorizontalAlignment = xlLeft
    If noteArea.VerticalAlignment <> xlTop Then _
        noteArea.VerticalAlignment = xlTop
    If Not CBool(noteArea.WrapText) Then noteArea.WrapText = True
    If CBool(noteArea.ShrinkToFit) Then noteArea.ShrinkToFit = False

    If textChanged Then
        requiredStart = InStr(1, noteText, requiredLabel, vbTextCompare)
        If requiredStart > 0 Then
            With noteArea.characters(requiredStart, Len(requiredLabel)).font
                .color = RGB(192, 0, 0)
                .bold = True
            End With
        End If
    End If

End Sub

' Prépare le guide, les types de tâche et le sélecteur de chemin critique, puis retire les anciens boutons de commandes désormais portés par le ruban et actualise les libellés de synthèse.
Public Sub Ensure_WBS_Main_Buttons()

    Dim ws As Worksheet

    Set ws = ThisWorkbook.Worksheets("WBS")
    WBS_SetLanguage Settings_GetOwnerLanguage("WBS")

    Ensure_WBS_Onboarding_Guide ws, False

    On Error Resume Next
    ws.Shapes("btn_WBS_FullReset").Delete
    On Error GoTo 0

    Ensure_WBS_TaskType_Input_Setup ws
    WBS_Onboarding_ApplyReadOnlyStyle ws.ListObjects("tbl_WBS")
    Ensure_CriticalPathMode_Toggle

    'Sheet command buttons are presented exclusively by the Ribbon.
    Dim commandName As Variant
    Dim commandShape As shape
    For Each commandName In Array("btn_WBS_Planning", "btn_WBS_Gantt", "btn_WBS_SCurve", "btn_WBS_ForcedPlanning", "btn_WBS_Full", "btn_WBS_ResetPlanning")
        Set commandShape = Nothing
        On Error Resume Next
        Set commandShape = ws.Shapes(CStr(commandName))
        On Error GoTo 0
        If Not commandShape Is Nothing Then commandShape.Delete
    Next commandName

    WBS_SetCellValueIfDifferent ws.Range("L1"), _
        TextCatalog_Get("WBS.SUMMARY.BASELINE_FINISH", WBS_CurrentLanguage())
    WBS_SetCellValueIfDifferent ws.Range("M1"), _
        TextCatalog_Get("WBS.SUMMARY.CALCULATED_FINISH", WBS_CurrentLanguage())
    WBS_SetCellValueIfDifferent ws.Range("N1"), _
        TextCatalog_Get("WBS.SUMMARY.DELAY", WBS_CurrentLanguage())

End Sub

' Applique la langue aux textes WBS et validations, puis ne reconstruit le guide que si son contenu diffère ; réapplique sinon le style des colonnes calculées.
Public Sub WBS_ApplyLanguage(Optional ByVal languageCode As String = "")

    Dim ws As Worksheet
    Dim tbl As ListObject

    On Error GoTo ErrHandler

    Set ws = ThisWorkbook.Worksheets("WBS")

    If Trim$(languageCode) <> "" Then
        WBS_SetLanguage languageCode
    Else
        EnsureWBSLanguageInitialized
    End If

    WBS_SetShapeText ws, "btn_WBS_Planning", TextCatalog_Get(TXT_WBS_UPDATE_PLANNING_LABEL, WBS_CurrentLanguage())
    WBS_SetShapeText ws, "btn_WBS_Gantt", TextCatalog_Get(TXT_WBS_UPDATE_GANTT_LABEL, WBS_CurrentLanguage())
    WBS_SetShapeText ws, "btn_WBS_SCurve", TextCatalog_Get(TXT_WBS_UPDATE_SCURVE_LABEL, WBS_CurrentLanguage())
    WBS_SetShapeText ws, "btn_WBS_ForcedPlanning", TextCatalog_Get(TXT_WBS_FORCED_UPDATE_LABEL, WBS_CurrentLanguage())
    WBS_SetShapeText ws, "btn_WBS_Full", TextCatalog_Get(TXT_WBS_FULL_UPDATE_LABEL, WBS_CurrentLanguage())
    WBS_SetShapeText ws, "btn_WBS_ResetPlanning", TextCatalog_Get(TXT_WBS_RESET_PLANNING_LABEL, WBS_CurrentLanguage())

    WBS_SetCellValueIfDifferent ws.Range("L1"), _
        TextCatalog_Get("WBS.SUMMARY.BASELINE_FINISH", WBS_CurrentLanguage())
    WBS_SetCellValueIfDifferent ws.Range("M1"), _
        TextCatalog_Get("WBS.SUMMARY.CALCULATED_FINISH", WBS_CurrentLanguage())
    WBS_SetCellValueIfDifferent ws.Range("N1"), _
        TextCatalog_Get("WBS.SUMMARY.DELAY", WBS_CurrentLanguage())

    Set tbl = ws.ListObjects("tbl_WBS")
    WBS_ApplyLocalizedInputValidations tbl
    If Not WBS_Onboarding_LocalizedContentIsCurrent(ws, tbl) Then
        WBS_Onboarding_ApplyLocalizedContent ws, tbl
    Else
        ' The guide may be current while a reset/import has replaced its data rows.
        WBS_Onboarding_ApplyReadOnlyStyle tbl
    End If

    Exit Sub

ErrHandler:
    Err.Raise Err.number, "WBS_ApplyLanguage", Err.description

End Sub

' Remet à zéro les compteurs de vérification, reconstruction et accès aux commentaires modernes du guide.
Public Sub WBS_OnboardingInstrumentation_Reset()

    gWBSOnboardingLocalizedCheckCount = 0
    gWBSOnboardingLocalizedRebuildCount = 0
    gWBSOnboardingStructuralMutationCount = 0
    gWBSOnboardingThreadedReadCount = 0
    gWBSOnboardingThreadedAddCount = 0
    gWBSOnboardingThreadedClearCount = 0

End Sub

' Restitue les compteurs et le résultat de détection des commentaires modernes pour mesurer le travail réellement effectué sur le guide.
Public Function WBS_OnboardingInstrumentation_Snapshot() As String

    WBS_OnboardingInstrumentation_Snapshot = _
        "checks=" & CStr(gWBSOnboardingLocalizedCheckCount) & _
        ";rebuilds=" & CStr(gWBSOnboardingLocalizedRebuildCount) & _
        ";structural=" & CStr(gWBSOnboardingStructuralMutationCount) & _
        ";threadedReads=" & CStr(gWBSOnboardingThreadedReadCount) & _
        ";threadedAdds=" & CStr(gWBSOnboardingThreadedAddCount) & _
        ";threadedClears=" & CStr(gWBSOnboardingThreadedClearCount) & _
        ";threadedSupport=" & ExcelCompatibility_ThreadedCommentsProbeStatus()

End Function

' Évite une écriture Excel lorsque le libellé attendu est déjà présent dans la cellule.
Private Sub WBS_SetCellValueIfDifferent( _
    ByVal target As Range, _
    ByVal expectedValue As String)

    If target Is Nothing Then Exit Sub
    If CStr(target.Value2) <> expectedValue Then target.value = expectedValue

End Sub

' Fixe la langue WBS en mémoire à FR ou EN, avec repli sur EN pour une valeur inconnue ; ne persiste pas ce choix.
Public Sub WBS_SetLanguage(ByVal languageCode As String)

    Select Case UCase$(Trim$(languageCode))
        Case "FR"
            gWBSLanguage = "FR"
        Case "EN"
            gWBSLanguage = "EN"
        Case Else
            gWBSLanguage = "EN"
    End Select

End Sub

' Retourne la langue WBS de session après avoir garanti une valeur FR ou EN.
Public Function WBS_CurrentLanguage() As String

    EnsureWBSLanguageInitialized
    WBS_CurrentLanguage = gWBSLanguage

End Function

' Ramène une langue de session absente ou invalide à EN sans lire les paramètres persistés.
Private Sub EnsureWBSLanguageInitialized()

    If UCase$(Trim$(gWBSLanguage)) <> "FR" And UCase$(Trim$(gWBSLanguage)) <> "EN" Then
        gWBSLanguage = "EN"
    End If

End Sub

' Actualise le texte d'une forme WBS existante seulement si nécessaire et ignore une forme absente.
Private Sub WBS_SetShapeText( _
    ByVal ws As Worksheet, _
    ByVal shapeName As String, _
    ByVal captionText As String)

    Dim shp As shape

    If ws Is Nothing Then Exit Sub

    On Error Resume Next
    Set shp = ws.Shapes(shapeName)
    On Error GoTo 0

    If shp Is Nothing Then Exit Sub

    If CStr(shp.TextFrame2.TextRange.text) <> captionText Then
        shp.TextFrame2.TextRange.text = captionText
    End If

End Sub

' Crée ou repositionne un bouton flottant avec sa macro et sa présentation ; son existence ne signifie pas que les commandes principales l'utilisent encore.
Private Sub CreateOrUpdateWBSFloatingButton( _
    ByVal ws As Worksheet, _
    ByVal shpName As String, _
    ByVal captionText As String, _
    ByVal macroName As String, _
    ByVal leftPos As Double, _
    ByVal topPos As Double, _
    ByVal btnWidth As Double, _
    ByVal btnHeight As Double, _
    ByVal fillColor As Long)

    Dim shp As shape

    On Error Resume Next
    Set shp = ws.Shapes(shpName)
    On Error GoTo 0

    If shp Is Nothing Then
        Set shp = ws.Shapes.AddShape( _
            msoShapeRoundedRectangle, _
            leftPos, _
            topPos, _
            btnWidth, _
            btnHeight)
        shp.name = shpName
    End If

    shp.left = leftPos
    shp.top = topPos
    shp.width = btnWidth
    shp.height = btnHeight
    shp.OnAction = macroName
    shp.Placement = xlFreeFloating

    With shp.TextFrame2
        .TextRange.text = captionText
        .TextRange.font.size = 10
        .TextRange.font.bold = msoTrue
        .TextRange.font.fill.ForeColor.RGB = RGB(255, 255, 255)
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.ParagraphFormat.alignment = msoAlignCenter
        .MarginLeft = 6
        .MarginRight = 6
        .MarginTop = 2
        .MarginBottom = 2
    End With

    shp.fill.ForeColor.RGB = fillColor
    shp.Line.ForeColor.RGB = RGB(150, 150, 150)
    shp.Line.weight = 1

End Sub

' Normalise les types des lignes identifiées, met Task par défaut et vide le type des lignes sans identité, puis réinstalle les validations de saisie.
Private Sub Ensure_WBS_TaskType_Input_Setup(ByVal ws As Worksheet)

    Dim tbl As ListObject
    Dim rng As Range
    Dim cell As Range
    Dim normalizedValue As String
    Dim rowIndex As Long
    Dim oldEvents As Boolean

    If ws Is Nothing Then Exit Sub

    On Error GoTo SafeExit

    On Error Resume Next
    Set tbl = ws.ListObjects("tbl_WBS")
    On Error GoTo SafeExit

    If tbl Is Nothing Then Exit Sub
    If tbl.DataBodyRange Is Nothing Then Exit Sub

    If Not WBS_TableHasSchemaColumn(tbl, VTS_COL_TASK_TYPE) Then
        Err.Raise vbObjectError + 2310, "Ensure_WBS_TaskType_Input_Setup", _
            PlanningMessageText_Format("WBS.ERROR.MISSING_TASK_TYPE_COLUMN")
    End If

    Set rng = SchemaListColumn(tbl, VTS_TABLE_WBS, VTS_COL_TASK_TYPE).DataBodyRange

    oldEvents = Application.EnableEvents
    Application.EnableEvents = False

    For Each cell In rng.cells

        rowIndex = cell.row - rng.row + 1

        If Not WBSButtons_RowHasTaskIdentity(tbl, rowIndex) Then
            If Trim$(CStr(cell.value)) <> "" Then cell.ClearContents
        Else
            normalizedValue = Normalize_WBS_TaskType_Value(cell.value)

            If Trim$(CStr(cell.value)) = "" Then
                cell.value = "Task"
            ElseIf CStr(cell.value) <> normalizedValue Then
                cell.value = normalizedValue
            End If
        End If

    Next cell

    WBS_ApplyLocalizedInputValidations tbl

    rng.numberFormat = "@"

SafeExit:
    Application.EnableEvents = oldEvents

    If Err.number <> 0 Then
        WBSButtons_ShowConsoleError _
            "WBS.ERROR.TASK_TYPE_SETUP", _
            TextCatalog_Arguments("Details", Err.description)
    End If

End Sub

' Ramène les variantes reconnues aux valeurs Task, Milestone ou Level of Effort, en conservant les valeurs inconnues pour leur traitement ultérieur.
Private Function Normalize_WBS_TaskType_Value(ByVal rawValue As Variant) As String

    Dim s As String

    s = UCase$(Trim$(CStr(rawValue)))

    Select Case s

        Case "", "TASK", "STANDARD", "NORMAL"
            Normalize_WBS_TaskType_Value = "Task"

        Case "MILESTONE", "MS", "JALON"
            Normalize_WBS_TaskType_Value = "Milestone"

        Case "LEVEL OF EFFORT", "LOE", "LEVEL-OF-EFFORT", "LEVEL_OF_EFFORT"
            Normalize_WBS_TaskType_Value = "Level of Effort"

        Case Else
            Normalize_WBS_TaskType_Value = CStr(rawValue)

    End Select

End Function

' Considère une ligne WBS comme identifiée dès qu'elle contient un ID ou un code WBS.
Private Function WBSButtons_RowHasTaskIdentity( _
    ByVal tbl As ListObject, _
    ByVal rowIndex As Long) As Boolean

    Dim idVal As String
    Dim wbsVal As String

    On Error GoTo SafeExit

    If tbl Is Nothing Then Exit Function
    If tbl.DataBodyRange Is Nothing Then Exit Function
    If rowIndex < 1 Or rowIndex > tbl.ListRows.count Then Exit Function

    If WBS_TableHasSchemaColumn(tbl, VTS_COL_ID) Then
        idVal = Trim$(CStr(SchemaListColumn(tbl, VTS_TABLE_WBS, VTS_COL_ID).DataBodyRange.cells(rowIndex, 1).value))
    End If

    If WBS_TableHasSchemaColumn(tbl, VTS_COL_WBS) Then
        wbsVal = Trim$(CStr(SchemaListColumn(tbl, VTS_TABLE_WBS, VTS_COL_WBS).DataBodyRange.cells(rowIndex, 1).value))
    End If

    wbsVal = Replace$(wbsVal, ",", ".")
    WBSButtons_RowHasTaskIdentity = (idVal <> "" Or wbsVal <> "")

SafeExit:
End Function

' Vérifie la présence d'une colonne métier en passant par son titre physique dans la langue courante du schéma.
Private Function WBS_TableHasSchemaColumn(ByVal tbl As ListObject, ByVal columnKey As String) As Boolean

    WBS_TableHasSchemaColumn = WBS_TableHasPhysicalColumn( _
        tbl, SchemaCurrentColumnTitle(VTS_TABLE_WBS, columnKey))

End Function


' Recherche une colonne par son nom Excel exact sans propager l'erreur d'absence.
Private Function WBS_TableHasPhysicalColumn(ByVal tbl As ListObject, ByVal columnName As String) As Boolean

    Dim col As listColumn

    On Error Resume Next
    Set col = tbl.ListColumns(columnName)
    On Error GoTo 0

    WBS_TableHasPhysicalColumn = Not col Is Nothing

End Function

' Transforme une erreur WBS identifiée par clé de texte en message bloquant et la transmet au circuit commun de console.
Private Sub WBSButtons_ShowConsoleError( _
    ByVal messageKey As String, _
    Optional ByVal namedArguments As Object = Nothing)

    Dim consoleMessages As Collection

    Set consoleMessages = New Collection

    CalcBridge_AddConsoleMessage consoleMessages, _
        "STOP", _
        PlanningMessageText_Format(messageKey, namedArguments, namedArguments)

    CalcBridge_ShowPlanningConsole consoleMessages

End Sub

















