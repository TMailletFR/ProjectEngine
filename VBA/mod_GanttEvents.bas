Attribute VB_Name = "mod_GanttEvents"
Option Explicit

' Nom et mission : mod_GanttEvents contrôle les modifications de cellules saisies dans le Gantt.
' Responsabilité : accepte les zones de test autorisées, normalise leurs dates et pourcentages et annule les modifications interdites ou invalides.
' Entrées : feuille GANTT et plage modifiée, indicateur d'écriture interne et format de date configuré.
' Sorties : saisies validées ou annulées, messages bloquants et demande de réconciliation de la surveillance des déplacements.
' Interactions : le répartiteur de changements l'appelle ; les règles de saisie de test, CoreBridge et GanttDrag assurent les traitements spécialisés.
' Limites : ignore les écritures internes et les modifications commençant au-dessus des tâches ; ne lance ni moteur de planning ni moteur de rendu.


' Contrôle les cellules de test modifiées, annule une zone interdite ou une date ou un pourcentage invalide et normalise les valeurs admises. Restaure les événements et réconcilie ensuite la surveillance Gantt lorsque le traitement a commencé.
Public Sub Handle_Gantt_Change(ByVal ws As Worksheet, ByVal Target As Range)

    Dim cell As Range
    Dim isValidArea As Boolean
    Dim consoleMessages As Collection
    Dim oldEvents As Boolean
    Dim shouldReconcileWatch As Boolean
    Dim errNumber As Long
    Dim dateFormat As String

    Const COL_TEST_START As Long = 5
    Const COL_TEST_FINISH As Long = 6
    Const COL_TEST_PROGRESS As Long = 9
    Const FIRST_TASK_ROW As Long = 5

    oldEvents = Application.EnableEvents
    On Error GoTo SafeExit

    Set consoleMessages = New Collection
    dateFormat = Settings_GetDateNumberFormat()

    If Target Is Nothing Then Exit Sub

    If GetGanttInternalWrite() Then Exit Sub

    If Target.Row < FIRST_TASK_ROW Then Exit Sub

    shouldReconcileWatch = True
    Application.EnableEvents = False

    For Each cell In Target.Cells

        If cell.Row < FIRST_TASK_ROW Then GoTo NextCell

        isValidArea = IsEditableTestCell(ws, cell)

        If Not isValidArea Then

            Application.Undo

            GanttEvents_AddConsoleMessage consoleMessages, "STOP", _
                "GANTT.EVENTS.INPUT_AREA_INVALID"

            CalcBridge_ShowPlanningConsole consoleMessages
            GoTo SafeExit

        End If

        If cell.Column = COL_TEST_START Or cell.Column = COL_TEST_FINISH Then

            If Trim$(CStr(cell.value)) <> "" Then

                If Not IsDate(cell.value) Then

                    Application.Undo

                    GanttEvents_AddConsoleMessage consoleMessages, "STOP", _
                        "GANTT.EVENTS.DATE_INVALID"

                    CalcBridge_ShowPlanningConsole consoleMessages
                    GoTo SafeExit

                Else

                    cell.value = CDate(cell.value)
                    cell.NumberFormat = dateFormat

                End If

            End If

        End If

        If cell.Column = COL_TEST_PROGRESS Then

            If Trim$(CStr(cell.value)) <> "" Then

                If Not IsNumeric(cell.value) Then

                    Application.Undo

                    GanttEvents_AddConsoleMessage consoleMessages, "STOP", _
                        "GANTT.EVENTS.PERCENT_INVALID"

                    CalcBridge_ShowPlanningConsole consoleMessages
                    GoTo SafeExit

                Else

                    NormalizeGanttTestPercentCell cell

                End If

            End If

        End If

NextCell:
    Next cell

SafeExit:
    errNumber = Err.Number
    Application.EnableEvents = oldEvents

    If errNumber <> 0 Then

        If consoleMessages Is Nothing Then Set consoleMessages = New Collection

        GanttEvents_AddConsoleMessage consoleMessages, "STOP", _
            "GANTT.EVENTS.HANDLE_ERROR"

        CalcBridge_ShowPlanningConsole consoleMessages

    End If

    If shouldReconcileWatch Then
        On Error Resume Next
        GanttDrag_ReconcileWatchState
        On Error GoTo 0
    End If

End Sub

' Ajoute à la collection d'erreurs de saisie Gantt un message de catalogue via la fabrique commune CoreBridge.
Private Sub GanttEvents_AddConsoleMessage( _
    ByVal consoleMessages As Collection, _
    ByVal msgType As String, _
    ByVal messageKey As String)

    If consoleMessages Is Nothing Then Exit Sub

    CalcBridge_AddConsoleMessage consoleMessages, msgType, _
        PlanningMessageText_Format(messageKey, Nothing, Nothing)

End Sub



