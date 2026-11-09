VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

' Nom et mission : ThisWorkbook adapte les événements Excel au cycle de vie de ProjectEngine.
' Responsabilité : branche les événements applicatifs et coordonne ouverture, activation, sauvegarde et fermeture avec les services propriétaires.
' Entrées : événements du classeur et des feuilles, état du schéma, tutoriel actif et contexte financier.
' Sorties : paramètres réhydratés, interfaces reliées, surveillance Gantt adaptée et sauvegarde ou fermeture éventuellement refusée.
' Interactions : délègue à WorkbookSchema, Settings, Ribbon, Finance, ProjectTutorial, ProjectWelcome et aux services de cycle de vie Gantt.
' Limites : ne calcule pas le planning ni le rendu ; l'ouverture laisse le Gantt en attente et la décision native Excel de sauvegarder ou non reste à l'utilisateur.


'===============================================================================
' DOMAINE / DOMAIN : Workbook Lifecycle
'
' FR
' Recoit les callbacks Excel du classeur et initialise les services d'evenements et de drag.
' Reste un point d'entree Excel ; il ne fournit aucun service metier.
'
' EN
' Receives workbook Excel callbacks and initializes event and drag services.
' Remains an Excel entry point and provides no business service.
'
' CONTRATS / CONTRACTS : Init_AppEvents
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Workbook_Open, Workbook_Activate, Workbook_SheetActivate, Workbook_SheetDeactivate, Workbook_Deactivate, Workbook_BeforeClose
'===============================================================================


Dim gAppEvents As clsAppEvents

' Nettoie les surbrillances, vérifie le schéma puis rétablit événements, paramètres et interfaces enregistrées ; marque le Gantt en attente sans lancer un rendu initial et propose l'accueil si nécessaire.
Private Sub Workbook_Open()
    Dim sheetBefore As String
    Dim startedAt As Double

    ProjectTutorial_Cleanup
    If Not WorkbookSchema_OpenAllowed() Then Exit Sub
    GanttOpenLifecycle_BeginTrace "Workbook_Open"
    sheetBefore = ThisWorkbook_ActiveSheetName()

    startedAt = Timer
    Init_AppEvents
    GanttOpenLifecycle_Record "Workbook_Open.Init_AppEvents", "", sheetBefore, ThisWorkbook_ActiveSheetName(), ThisWorkbook_MsSince(startedAt)

    startedAt = Timer
    Settings_HydrateRuntimeState
    Settings_RemoveLegacyMigrationCommand
    Finance_BindSavedView
    GanttOpenLifecycle_Record "Workbook_Open.Settings_HydrateRuntimeState", "", ThisWorkbook_ActiveSheetName(), ThisWorkbook_ActiveSheetName(), ThisWorkbook_MsSince(startedAt)

    startedAt = Timer
    Ensure_WBS_Main_Buttons
    GanttOpenLifecycle_Record "Workbook_Open.Ensure_WBS_Main_Buttons", "", ThisWorkbook_ActiveSheetName(), ThisWorkbook_ActiveSheetName(), ThisWorkbook_MsSince(startedAt)

    If UCase$(ThisWorkbook_ActiveSheetName()) = "GANTT" Then
        StartGanttDragWatchIfActive
        GanttColdState_MarkPending "Workbook_OpenGanttPassive"
    Else
        GanttColdState_MarkPending "Workbook_OpenNonGantt"
    End If

    StartGanttDragWatchIfActive
    GanttOpenLifecycle_Record "Workbook_Open.Complete", "", sheetBefore, ThisWorkbook_ActiveSheetName(), 0#
    Ribbon_WorkbookOpened
    ProjectWelcome_ShowIfNeeded
End Sub

' Reconnecte les événements et adapte Ribbon et surveillance Gantt à l'activation, en préservant le traitement passif du tutoriel et les restrictions du schéma.
Private Sub Workbook_Activate()
    If ProjectTutorial_IsPassiveNavigation() Then
        GanttDrag_PauseForLifecycle
        Ribbon_WorkbookActivated
        Exit Sub
    End If
    If Not WorkbookSchema_WritesAllowed() Then
        Ribbon_WorkbookActivated
        Exit Sub
    End If
    Init_AppEvents
    Settings_RemoveLegacyMigrationCommand
    StartGanttDragWatchIfActive
    Ribbon_WorkbookActivated
End Sub

' Adapte l'interface à la feuille activée ; sur GANTT, termine uniquement une demande explicite de rendu différé et réarme sa surveillance, sauf navigation passive ou écritures interdites.
Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    If ProjectTutorial_IsPassiveNavigation() Then
        GanttDrag_PauseForLifecycle
        Ribbon_WorksheetActivated
        Exit Sub
    End If
    If Not WorkbookSchema_WritesAllowed() Then
        Ribbon_WorksheetActivated
        Exit Sub
    End If
    Init_AppEvents
    If Not Sh Is Nothing Then
        If CStr(Sh.name) = "GANTT" Then
            GanttDrag_EnsureArmed
            If GanttDeferredRender_IsPending() Then
                GanttDeferredRender_FinishIfPending "Workbook_SheetActivate"
            End If
            GanttDrag_EnsureArmed
        End If
    End If
    Ribbon_WorksheetActivated
End Sub

' Met en pause la surveillance des déplacements de formes lorsqu'on quitte GANTT.
Private Sub Workbook_SheetDeactivate(ByVal Sh As Object)
    If Sh Is Nothing Then Exit Sub
    If CStr(Sh.name) = "GANTT" Then GanttDrag_PauseForLifecycle
End Sub

' Prévient le tutoriel de la perte de focus du classeur et suspend la surveillance des déplacements Gantt.
Private Sub Workbook_Deactivate()
    ProjectTutorial_WorkbookDeactivated
    GanttDrag_PauseForLifecycle
End Sub

' Refuse les clôtures incompatibles avec un brouillon ou le tutoriel. La surveillance reste active jusqu'à la désactivation effective du classeur, pour préserver Annuler dans le dialogue natif Excel.
Private Sub Workbook_BeforeClose(Cancel As Boolean)
    Dim errorNumber As Long, errorSource As String, errorDescription As String
    On Error GoTo CloseBlocked
    If Finance_ExpenseSheetActive() Then
        Cancel = True
        MsgBox Finance_Text("DRAFT_PENDING"), vbExclamation, "ProjectEngine Finance"
        Exit Sub
    End If
    If Not ProjectTutorial_BeforeClose() Then
        Cancel = True
        CalcBridge_ShowSingleConsoleMessage "WARNING", "TUTORIAL.CLOSE.RETRY"
        Exit Sub
    End If
    ' Excel retains its native Save / Don't save / Cancel choice.
    ' BeforeSave persists and validates the view only when saving is requested.
    ' Workbook_Deactivate suspend déjà la minuterie lors de la vraie fermeture.
    ' Ne pas l'arrêter ici : le choix natif Annuler ne produit pas de réactivation.
    Exit Sub
CloseBlocked:
    errorNumber = Err.Number: errorSource = Err.Source: errorDescription = Err.Description
    Cancel = True
    On Error Resume Next
    CalcBridge_ShowSingleConsoleMessage "STOP", "COMMON.ERROR.PROCEDURE_INLINE", _
        TextCatalog_Arguments("Procedure", "Workbook_BeforeClose", "Details", _
            CStr(errorNumber) & " | " & errorSource & " | " & errorDescription)
    On Error GoTo 0
End Sub


' Retire les surbrillances pédagogiques puis demande à Finance de valider et persister ses données ; annule la sauvegarde si l'une de ces étapes échoue.
Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    Dim errorNumber As Long, errorSource As String, errorDescription As String
    On Error GoTo SaveBlocked
    If Not ProjectTutorial_BeforeSave() Then
        Cancel = True
        CalcBridge_ShowSingleConsoleMessage "STOP", "TUTORIAL.SAVE.BLOCKED"
        Exit Sub
    End If
    Finance_Flush
    Exit Sub
SaveBlocked:
    errorNumber = Err.Number: errorSource = Err.Source: errorDescription = Err.Description
    Cancel = True
    On Error Resume Next
    CalcBridge_ShowSingleConsoleMessage "STOP", "COMMON.ERROR.PROCEDURE_INLINE", _
        TextCatalog_Arguments("Procedure", "Workbook_BeforeSave", "Details", _
            CStr(errorNumber) & " | " & errorSource & " | " & errorDescription)
    On Error GoTo 0
End Sub


' Transmet au tutoriel le résultat réel de sauvegarde pour rétablir sa présentation temporaire sans perdre l'état sauvegardé acquis.
Private Sub Workbook_AfterSave(ByVal Success As Boolean)
    ProjectTutorial_AfterSave Success
End Sub

' Arme la surveillance uniquement lorsque la feuille active est GANTT dans ce classeur, sans agir sur un autre classeur.
Private Sub StartGanttDragWatchIfActive()

    On Error GoTo SafeExit

    If Application.ActiveSheet Is Nothing Then Exit Sub
    If Not (Application.ActiveSheet.parent Is Me) Then Exit Sub
    If CStr(Application.ActiveSheet.name) <> "GANTT" Then Exit Sub

    GanttDrag_EnsureArmed

SafeExit:

End Sub


' Fournit le nom de la feuille active seulement si elle appartient à ce classeur pour les traces d'ouverture.
Private Function ThisWorkbook_ActiveSheetName() As String

    On Error Resume Next
    If Not Application.ActiveSheet Is Nothing Then
        If Application.ActiveSheet.parent Is Me Then
            ThisWorkbook_ActiveSheetName = CStr(Application.ActiveSheet.name)
        End If
    End If
    On Error GoTo 0

End Function


' Mesure la durée d'une phase d'ouverture en millisecondes, en corrigeant le passage à minuit du compteur Timer.
Private Function ThisWorkbook_MsSince(ByVal startedAt As Double) As Double

    Dim nowValue As Double

    nowValue = Timer
    If nowValue < startedAt Then nowValue = nowValue + 86400#
    ThisWorkbook_MsSince = (nowValue - startedAt) * 1000#

End Function

' Crée au besoin le récepteur d'événements applicatifs et le relie à l'instance Excel courante sans le recréer s'il est déjà branché.
Public Sub Init_AppEvents()

    If gAppEvents Is Nothing Then
        Set gAppEvents = New clsAppEvents
    End If

    If gAppEvents.App Is Nothing Then
        Set gAppEvents.App = Application
    End If

End Sub










