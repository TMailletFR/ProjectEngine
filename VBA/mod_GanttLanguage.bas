Attribute VB_Name = "mod_GanttLanguage"
Option Explicit

' Nom et mission : mod_GanttLanguage applique les textes français ou anglais à la présentation fixe du Gantt.
' Responsabilité : mémoriser la langue Gantt en session et actualiser les titres, en-têtes et textes des commandes présentes.
' Entrées : code de langue facultatif, clés du catalogue et cellules ou formes de la feuille GANTT.
' Sorties : libellés visibles actualisés seulement lorsque leur texte change, avec restauration des protections temporaires d'écriture.
' Interactions : TextCatalog fournit les traductions ; le garde d'écriture interne du Gantt évite de traiter ces changements comme des saisies utilisateur.
' Limites : ne modifie ni dates ni calculs et ne reconstruit pas les formes absentes ; sans langue de session valide, choisit EN plutôt que de lire lui-même les préférences globales.


'===============================================================================
' DOMAINE / DOMAIN : Gantt
'
' FR
' Possede la langue runtime et les traductions UI du domaine.
' Ne modifie aucun calcul ni etat metier.
'
' EN
' Owns domain runtime language and UI translations.
' Changes no calculation or business state.
'
' CONTRATS / CONTRACTS : Gantt_ApplyLanguage, Gantt_SetLanguage, Gantt_CurrentLanguage
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


' GANTT FR/EN labels and language state.
'=====================================================

Private Const GANTT_SHEET As String = "GANTT"
Private Const TITLE_ROW As Long = 1
Private Const HEADER_ROW_2 As Long = 4
Private Const COL_WBS As Long = 1
Private Const BTN_RESET_NAME As String = "btn_Gantt_Reset"
Private Const BTN_SCENARIO_NAME As String = "btn_Gantt_Scenario"
Private Const BTN_TEST_NAME As String = "btn_Gantt_Test"
Private Const BTN_LOCK_NAME As String = "btn_Gantt_Lock"
Private Const BTN_VIEW_LEFT_NAME As String = "btn_Gantt_View_Left"
Private Const BTN_SCALE_LEFT_NAME As String = "btn_Gantt_Scale_Left"
Private Const BTN_CONSTRAINT_LEFT_NAME As String = "btn_Gantt_Constraint_Left"
Private Const BTN_CP_LEFT_NAME As String = "btn_Gantt_CP_Left"
Private Const BTN_CP_MULTI_LEFT_NAME As String = "lbl_GANTT_CPMode_Toggle"

Private gGanttLanguage As String

' Actualise les titres, colonnes et textes des commandes Gantt avec la langue choisie, sous protection d'écriture interne. Restaure événements et protection antérieurs même si une traduction échoue.
Public Sub Gantt_ApplyLanguage(Optional ByVal languageCode As String = "")

    Dim ws As Worksheet
    Dim oldEvents As Boolean
    Dim oldInternalWrite As Boolean
    Dim stateCaptured As Boolean
    Dim errorDescription As String

    On Error GoTo ErrHandler

    oldEvents = Application.EnableEvents
    oldInternalWrite = GetGanttInternalWrite()
    stateCaptured = True
    Application.EnableEvents = False
    SetGanttInternalWrite True

    Set ws = ThisWorkbook.Worksheets(GANTT_SHEET)

    If Trim$(languageCode) <> "" Then
        Gantt_SetLanguage languageCode
    Else
        EnsureGanttLanguageInitialized
    End If

    Gantt_SetCellTextIfDifferent ws.cells(TITLE_ROW, COL_WBS), TextCatalog_Get("GANTT.VIEW.TITLE", Gantt_CurrentLanguage())

    Gantt_SetCellTextIfDifferent ws.Range("A" & HEADER_ROW_2), "WBS"
    Gantt_SetCellTextIfDifferent ws.Range("B" & HEADER_ROW_2), TextCatalog_Get("GANTT.COLUMN.TASK_NAME", Gantt_CurrentLanguage())
    Gantt_SetCellTextIfDifferent ws.Range("C" & HEADER_ROW_2), TextCatalog_Get("GANTT.COLUMN.START", Gantt_CurrentLanguage())
    Gantt_SetCellTextIfDifferent ws.Range("D" & HEADER_ROW_2), TextCatalog_Get("GANTT.COLUMN.FINISH", Gantt_CurrentLanguage())
    Gantt_SetCellTextIfDifferent ws.Range("E" & HEADER_ROW_2), TextCatalog_Get("GANTT.COLUMN.TEST_START", Gantt_CurrentLanguage())
    Gantt_SetCellTextIfDifferent ws.Range("F" & HEADER_ROW_2), TextCatalog_Get("GANTT.COLUMN.TEST_FINISH", Gantt_CurrentLanguage())
    Gantt_SetCellTextIfDifferent ws.Range("G" & HEADER_ROW_2), TextCatalog_Get("GANTT.COLUMN.DURATION", Gantt_CurrentLanguage())
    Gantt_SetCellTextIfDifferent ws.Range("H" & HEADER_ROW_2), "%"
    Gantt_SetCellTextIfDifferent ws.Range("I" & HEADER_ROW_2), TextCatalog_Get("GANTT.COLUMN.TEST_PROGRESS", Gantt_CurrentLanguage())
    Gantt_SetCellTextIfDifferent ws.Range("J" & HEADER_ROW_2), TextCatalog_Get("GANTT.COLUMN.LOGIC", Gantt_CurrentLanguage())

    Gantt_SetShapeText ws, BTN_RESET_NAME, TextCatalog_Get("GANTT.COMMAND.RESET", Gantt_CurrentLanguage())
    Gantt_SetShapeText ws, BTN_SCENARIO_NAME, TextCatalog_Get("GANTT.COMMAND.SCENARIO", Gantt_CurrentLanguage())
    Gantt_SetShapeText ws, BTN_TEST_NAME, TextCatalog_Get("GANTT.COMMAND.TEST", Gantt_CurrentLanguage())
    Gantt_SetShapeText ws, BTN_LOCK_NAME, TextCatalog_Get("GANTT.COMMAND.LOCK", Gantt_CurrentLanguage())

    Gantt_SetShapeText ws, BTN_VIEW_LEFT_NAME, TextCatalog_Get("GANTT.CONTROL.VIEW", Gantt_CurrentLanguage())
    Gantt_SetShapeText ws, BTN_SCALE_LEFT_NAME, TextCatalog_Get("GANTT.CONTROL.SCALE", Gantt_CurrentLanguage())
    Gantt_SetShapeText ws, BTN_CONSTRAINT_LEFT_NAME, TextCatalog_Get("GANTT.CONTROL.CONSTRAINT", Gantt_CurrentLanguage())
    Gantt_SetShapeText ws, BTN_CP_LEFT_NAME, TextCatalog_Get("GANTT.CONTROL.PATH", Gantt_CurrentLanguage())
    Gantt_SetShapeText ws, BTN_CP_MULTI_LEFT_NAME, TextCatalog_Get("GANTT.CONTROL.MULTI_PROJECT", Gantt_CurrentLanguage())

    GoTo SafeExit

ErrHandler:
    errorDescription = Err.Description

SafeExit:
    If stateCaptured Then
        SetGanttInternalWrite oldInternalWrite
        Application.EnableEvents = oldEvents
    End If

    If errorDescription <> "" Then _
        Err.Raise vbObjectError + 5211, "Gantt_ApplyLanguage", errorDescription

End Sub

' Mémorise FR ou EN pour le Gantt, avec retour à EN lorsqu'un code différent est fourni.
Public Sub Gantt_SetLanguage(ByVal languageCode As String)

    Select Case UCase$(Trim$(languageCode))
        Case "FR"
            gGanttLanguage = "FR"
        Case "EN"
            gGanttLanguage = "EN"
        Case Else
            gGanttLanguage = "EN"
    End Select

End Sub

' Restitue la langue Gantt après initialisation de sa valeur de session si elle n'est pas encore valide.
Public Function Gantt_CurrentLanguage() As String

    EnsureGanttLanguageInitialized
    Gantt_CurrentLanguage = gGanttLanguage

End Function

' Initialise à EN toute langue Gantt de session absente ou non reconnue, sans lire d'autre préférence.
Private Sub EnsureGanttLanguageInitialized()

    If UCase$(Trim$(gGanttLanguage)) <> "FR" And UCase$(Trim$(gGanttLanguage)) <> "EN" Then
        gGanttLanguage = "EN"
    End If

End Sub

' Remplace le texte d'une forme nommée uniquement si elle existe et si le libellé diffère, sans recréer la forme.
Private Sub Gantt_SetShapeText( _
    ByVal ws As Worksheet, _
    ByVal shapeName As String, _
    ByVal captionText As String)

    Dim shp As Shape

    If ws Is Nothing Then Exit Sub

    On Error Resume Next
    Set shp = ws.Shapes(shapeName)
    On Error GoTo 0

    If shp Is Nothing Then Exit Sub

    If CStr(shp.TextFrame2.TextRange.Text) <> captionText Then
        shp.TextFrame2.TextRange.Text = captionText
    End If

End Sub

' Évite une écriture Excel lorsque la cellule contient déjà le libellé attendu.
Private Sub Gantt_SetCellTextIfDifferent( _
    ByVal targetCell As Range, _
    ByVal captionText As String)

    If targetCell Is Nothing Then Exit Sub
    If CStr(targetCell.value) <> captionText Then targetCell.value = captionText

End Sub
