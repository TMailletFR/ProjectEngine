Attribute VB_Name = "mod_GanttUiControls"
Option Explicit

' Nom et mission : mod_GanttUiControls construit et entretient les commandes de présentation placées dans la feuille GANTT.
' Responsabilité : géométrie, style, position des curseurs et liaisons de clic des interrupteurs de vue, échelle, contraintes et chemins analytiques.
' Entrées : feuille, états de présentation Gantt, langue du domaine et noms de macros à déclencher.
' Sorties : formes de commandes stables et visuels reflétant les modes courants.
' Interactions : lit les états communs du Gantt et les traductions du catalogue ; les macros associées aux clics portent les changements de mode.
' Limites : les commandes Test, scénario, verrouillage et remise à zéro appartiennent au ruban ; ce module ne doit ni calculer le planning ni posséder un rendu de tâches parallèle.


'===============================================================================
' DOMAINE / DOMAIN : Gantt
'
' FR
' Cree et actualise les boutons et toggles Gantt en conservant leurs noms OnAction.
' Ne doit pas contourner les contrats publics des autres domaines.
'
' EN
' Creates and refreshes Gantt buttons and toggles while preserving their OnAction names.
' Must not bypass public contracts owned by other domains.
'
' CONTRATS / CONTRACTS : GanttUiControls_EnsureCanonical, Ensure_Gantt_Test_Buttons, RefreshFixedHeaderToggleVisuals
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


' GANTT button/toggle creation and visual wrappers.
' Shape names and OnAction macro names are preserved.
'=====================================================

Private Const GANTT_SHEET As String = "GANTT"
Private Const TOGGLE_ROW_TOP As Long = 2
Private Const TOGGLE_ROW_BOTTOM As Long = 3
Private Const COL_WBS As Long = 1
Private Const BTN_VIEW_BG_NAME As String = "btn_Gantt_View_BG"
Private Const BTN_VIEW_KNOB_NAME As String = "btn_Gantt_View_Knob"
Private Const BTN_VIEW_LEFT_NAME As String = "btn_Gantt_View_Left"
Private Const BTN_VIEW_RIGHT_NAME As String = "btn_Gantt_View_Right"
Private Const BTN_CP_BG_NAME As String = "btn_Gantt_CP_BG"
Private Const BTN_CP_KNOB_NAME As String = "btn_Gantt_CP_Knob"
Private Const BTN_CP_LEFT_NAME As String = "btn_Gantt_CP_Left"
Private Const BTN_CP_RIGHT_NAME As String = "btn_Gantt_CP_Right"
Private Const BTN_CP_MULTI_BG_NAME As String = "shp_GANTT_CPMode_BG"
Private Const BTN_CP_MULTI_KNOB_NAME As String = "shp_GANTT_CPMode_Knob"
Private Const BTN_CP_MULTI_LEFT_NAME As String = "lbl_GANTT_CPMode_Toggle"
Private Const BTN_CONSTRAINT_BG_NAME As String = "btn_Gantt_Constraint_BG"
Private Const BTN_CONSTRAINT_KNOB_NAME As String = "btn_Gantt_Constraint_Knob"
Private Const BTN_CONSTRAINT_LEFT_NAME As String = "btn_Gantt_Constraint_Left"
Private Const BTN_SCALE_BG_NAME As String = "btn_Gantt_Scale_BG"
Private Const BTN_SCALE_KNOB_NAME As String = "btn_Gantt_Scale_Knob"
Private Const BTN_SCALE_LEFT_NAME As String = "btn_Gantt_Scale_Left"
Private Const BTN_SCALE_RIGHT_NAME As String = "btn_Gantt_Scale_Right"
Private Const BTN_RESET_NAME As String = "btn_Gantt_Reset"
Private Const BTN_SCENARIO_NAME As String = "btn_Gantt_Scenario"
Private Const BTN_TEST_NAME As String = "btn_Gantt_Test"
Private Const BTN_LOCK_NAME As String = "btn_Gantt_Lock"
Private Const GANTT_COMMAND_BUTTON_GAP As Double = 4
Private Const GANTT_SCALE_DAY As String = "DAY"
Private Const GANTT_SCALE_WEEK As String = "WEEK"
Private Const GANTT_SCALE_MONTH As String = "MONTH"
Private Const GANTT_VIEW_SUMMARY As String = "SUMMARY"
Private Const GANTT_ANALYTICS_PATH_NONE As String = "NONE"
Private Const GANTT_ANALYTICS_PATH_CP As String = "CP"
Private Const GANTT_ANALYTICS_PATH_LP As String = "LP"
Private Const GANTT_UI_GEOMETRY_TOLERANCE As Double = 0.01

' Retrouve la feuille GANTT et demande ses commandes de présentation actuelles ; malgré son nom, ne recrée pas les anciens boutons Test.
Public Sub Ensure_Gantt_Test_Buttons()

    Dim ws As Worksheet

    Set ws = ThisWorkbook.Worksheets(GANTT_SHEET)
    GanttUiControls_EnsureCanonical ws

End Sub

' Supprime les anciens boutons d'action désormais portés par le ruban et les libellés droits abandonnés, puis rétablit les seuls interrupteurs de présentation de la feuille.
Public Sub GanttUiControls_EnsureCanonical(ByVal ws As Worksheet)

    If ws Is Nothing Then Exit Sub

    Gantt_SetLanguage Settings_GetOwnerLanguage("GANTT")
    EnsureGanttViewInitialized

    'Command buttons are owned by the Ribbon; retain only sheet presentation controls.
    DeleteShapeIfExists ws, BTN_RESET_NAME
    DeleteShapeIfExists ws, BTN_SCENARIO_NAME
    DeleteShapeIfExists ws, BTN_TEST_NAME
    DeleteShapeIfExists ws, BTN_LOCK_NAME

    'Legacy right-side labels are not part of the current control contract.
    DeleteShapeIfExists ws, BTN_VIEW_RIGHT_NAME
    DeleteShapeIfExists ws, BTN_CP_RIGHT_NAME
    DeleteShapeIfExists ws, BTN_SCALE_RIGHT_NAME

    BuildFixedHeaderToggles ws
    RefreshFixedHeaderToggleVisuals ws
End Sub

' Dispose sur deux lignes fixes les contrôles de vue, d'échelle, de contraintes, de chemin analytique et de calcul par réseau, avec leurs macros de clic.
Private Sub BuildFixedHeaderToggles(ByVal ws As Worksheet)

    Dim X As Double
    Dim Y As Double

    Dim groupGap As Double
    Dim trackGap As Double

    Dim labelW1 As Double
    Dim labelW2 As Double
    Dim labelW3 As Double
    Dim labelW4 As Double
    Dim labelW5 As Double
    Dim analyticsTrackW As Double

    Dim trackW As Double
    Dim trackH As Double
    Dim knobSize As Double

    X = ws.cells(TOGGLE_ROW_TOP, COL_WBS).left + 5
    Y = ws.cells(TOGGLE_ROW_TOP, COL_WBS).top + 3

    trackGap = 7
    groupGap = 25
    
    'Detail / Summary
    labelW1 = 70
    
    'None / Critical Path / Longest Path
    labelW2 = 130
    
    'Day / Week / Month
    labelW3 = 78
    
    'Single / Multiple Project
    labelW4 = 95
    
    'Constraint
    labelW5 = 45
    
    trackW = 28
    analyticsTrackW = 46
    trackH = 12
    knobSize = 9

    CreateFixedHeaderToggle ws, _
        BTN_VIEW_LEFT_NAME, BTN_VIEW_BG_NAME, BTN_VIEW_KNOB_NAME, _
        X, Y, labelW1, TextCatalog_Get("GANTT.CONTROL.VIEW", Gantt_CurrentLanguage()), _
        X + labelW1 + trackGap, Y + 2, trackW, trackH, knobSize, _
        "Toggle_Gantt_View"

    X = X + labelW1 + trackGap + trackW + groupGap

    ThreePositionControl_Ensure ws, _
        BTN_SCALE_LEFT_NAME, BTN_SCALE_BG_NAME, BTN_SCALE_KNOB_NAME, _
        X, Y, labelW3, TextCatalog_Get("GANTT.CONTROL.SCALE", Gantt_CurrentLanguage()), _
        X + labelW3 + trackGap, Y + 2, analyticsTrackW, trackH, knobSize, _
        "Toggle_Gantt_Scale"

    X = X + labelW3 + trackGap + analyticsTrackW + groupGap

    CreateFixedHeaderToggle ws, _
        BTN_CONSTRAINT_LEFT_NAME, BTN_CONSTRAINT_BG_NAME, BTN_CONSTRAINT_KNOB_NAME, _
        X, Y, labelW5, TextCatalog_Get("GANTT.CONTROL.CONSTRAINT", Gantt_CurrentLanguage()), _
        X + labelW5 + trackGap, Y + 2, trackW, trackH, knobSize, _
        "Toggle_Gantt_Constraints"

    X = ws.cells(TOGGLE_ROW_BOTTOM, COL_WBS).left + 5
    Y = ws.cells(TOGGLE_ROW_BOTTOM, COL_WBS).top + 3

    ThreePositionControl_Ensure ws, _
        BTN_CP_LEFT_NAME, BTN_CP_BG_NAME, BTN_CP_KNOB_NAME, _
        X, Y, labelW2, TextCatalog_Get("GANTT.CONTROL.PATH", Gantt_CurrentLanguage()), _
        X + labelW2 + trackGap, Y + 2, analyticsTrackW, trackH, knobSize, _
        "Toggle_Gantt_CriticalPath"

    X = X + labelW2 + trackGap + analyticsTrackW + groupGap

    CreateFixedHeaderToggle ws, _
        BTN_CP_MULTI_LEFT_NAME, BTN_CP_MULTI_BG_NAME, BTN_CP_MULTI_KNOB_NAME, _
        X, Y, labelW4, TextCatalog_Get("GANTT.CONTROL.MULTI_PROJECT", Gantt_CurrentLanguage()), _
        X + labelW4 + trackGap, Y + 2, trackW, trackH, knobSize, _
        "Toggle_CriticalPathMode_FromGantt"

End Sub

' Crée ou ajuste un interrupteur binaire composé d'un libellé, d'une piste et d'un curseur. Évite les réécritures inutiles et réserve le clic aux éléments de commande, sans réécrire un libellé déjà créé.
Public Sub CreateFixedHeaderToggle( _
    ByVal ws As Worksheet, _
    ByVal labelName As String, _
    ByVal bgName As String, _
    ByVal knobName As String, _
    ByVal labelLeft As Double, _
    ByVal labelTop As Double, _
    ByVal labelWidth As Double, _
    ByVal labelText As String, _
    ByVal trackLeft As Double, _
    ByVal trackTop As Double, _
    ByVal trackWidth As Double, _
    ByVal trackHeight As Double, _
    ByVal knobSize As Double, _
    ByVal macroName As String)

    Dim shpLabel As shape
    Dim shpBg As shape
    Dim shpKnob As shape
    Dim knobTop As Double
    Dim labelCreated As Boolean

    Set shpLabel = GetShapeIfExists(ws, labelName)
    Set shpBg = GetShapeIfExists(ws, bgName)
    Set shpKnob = GetShapeIfExists(ws, knobName)

    If shpLabel Is Nothing Then
        Set shpLabel = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, labelLeft, labelTop, labelWidth, trackHeight + 4)
        shpLabel.name = labelName
        labelCreated = True
    End If

    With shpLabel
        GanttUiControls_SetShapeGeometry shpLabel, labelLeft, labelTop, labelWidth, trackHeight + 4
        If .Visible <> msoTrue Then .Visible = msoTrue
        If .Line.Visible <> msoFalse Then .Line.Visible = msoFalse
        If .fill.Visible <> msoFalse Then .fill.Visible = msoFalse
        If CStr(.OnAction) <> "" Then .OnAction = ""
        If .Placement <> xlMoveAndSize Then .Placement = xlMoveAndSize
        If .TextFrame2.VerticalAnchor <> msoAnchorMiddle Then .TextFrame2.VerticalAnchor = msoAnchorMiddle
        If GanttUiControls_DoubleDiffers(.TextFrame2.MarginLeft, 0) Then .TextFrame2.MarginLeft = 0
        If GanttUiControls_DoubleDiffers(.TextFrame2.MarginRight, 0) Then .TextFrame2.MarginRight = 0
        If GanttUiControls_DoubleDiffers(.TextFrame2.MarginTop, 0) Then .TextFrame2.MarginTop = 0
        If GanttUiControls_DoubleDiffers(.TextFrame2.MarginBottom, 0) Then .TextFrame2.MarginBottom = 0
        If labelCreated Then .TextFrame2.TextRange.text = labelText
        If GanttUiControls_DoubleDiffers(.TextFrame2.TextRange.font.size, 9.5) Then .TextFrame2.TextRange.font.size = 9.5
        If .TextFrame2.TextRange.font.bold <> msoTrue Then .TextFrame2.TextRange.font.bold = msoTrue
        If .TextFrame2.TextRange.font.fill.ForeColor.RGB <> RGB(0, 0, 0) Then .TextFrame2.TextRange.font.fill.ForeColor.RGB = RGB(0, 0, 0)
        If .TextFrame2.TextRange.ParagraphFormat.alignment <> msoAlignLeft Then .TextFrame2.TextRange.ParagraphFormat.alignment = msoAlignLeft
    End With

    If shpBg Is Nothing Then
        Set shpBg = ws.Shapes.AddShape(msoShapeRoundedRectangle, trackLeft, trackTop, trackWidth, trackHeight)
        shpBg.name = bgName
    End If

    With shpBg
        GanttUiControls_SetShapeGeometry shpBg, trackLeft, trackTop, trackWidth, trackHeight
        If .Visible <> msoTrue Then .Visible = msoTrue
        If GanttUiControls_DoubleDiffers(.Adjustments.item(1), 0.5) Then .Adjustments.item(1) = 0.5
        If CStr(.OnAction) <> macroName Then .OnAction = macroName
        If .Placement <> xlMoveAndSize Then .Placement = xlMoveAndSize
        If .fill.Visible <> msoTrue Then .fill.Visible = msoTrue
        If .Line.Visible <> msoTrue Then .Line.Visible = msoTrue
    End With

    knobTop = trackTop + ((trackHeight - knobSize) / 2)

    If shpKnob Is Nothing Then
        Set shpKnob = ws.Shapes.AddShape(msoShapeOval, trackLeft + 2, knobTop, knobSize, knobSize)
        shpKnob.name = knobName
    End If

    With shpKnob
        GanttUiControls_SetShapeGeometry shpKnob, .left, knobTop, knobSize, knobSize
        If .Visible <> msoTrue Then .Visible = msoTrue
        If CStr(.OnAction) <> macroName Then .OnAction = macroName
        If .Placement <> xlMoveAndSize Then .Placement = xlMoveAndSize
        If .fill.Visible <> msoTrue Then .fill.Visible = msoTrue
        If .Line.Visible <> msoTrue Then .Line.Visible = msoTrue
    End With

End Sub

' Prépare un contrôle à trois positions avec géométrie et placement configurables ; laisse son état horizontal à l'actualisation dédiée.
Public Sub ThreePositionControl_Ensure( _
    ByVal ws As Worksheet, _
    ByVal labelName As String, _
    ByVal bgName As String, _
    ByVal knobName As String, _
    ByVal labelLeft As Double, _
    ByVal labelTop As Double, _
    ByVal labelWidth As Double, _
    ByVal labelText As String, _
    ByVal trackLeft As Double, _
    ByVal trackTop As Double, _
    ByVal trackWidth As Double, _
    ByVal trackHeight As Double, _
    ByVal knobSize As Double, _
    ByVal macroName As String, _
    Optional ByVal shapePlacement As XlPlacement = xlMoveAndSize)

    Dim shpLabel As shape
    Dim shpBg As shape
    Dim shpKnob As shape
    Dim knobTop As Double
    Dim labelCreated As Boolean

    Set shpLabel = GetShapeIfExists(ws, labelName)
    Set shpBg = GetShapeIfExists(ws, bgName)
    Set shpKnob = GetShapeIfExists(ws, knobName)

    If shpLabel Is Nothing Then
        Set shpLabel = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, labelLeft, labelTop, labelWidth, trackHeight + 4)
        shpLabel.name = labelName
        labelCreated = True
    End If

    With shpLabel
        GanttUiControls_SetShapeGeometry shpLabel, labelLeft, labelTop, labelWidth, trackHeight + 4
        If .Visible <> msoTrue Then .Visible = msoTrue
        If .Line.Visible <> msoFalse Then .Line.Visible = msoFalse
        If .fill.Visible <> msoFalse Then .fill.Visible = msoFalse
        If CStr(.OnAction) <> "" Then .OnAction = ""
        If .Placement <> shapePlacement Then .Placement = shapePlacement
        If .TextFrame2.VerticalAnchor <> msoAnchorMiddle Then .TextFrame2.VerticalAnchor = msoAnchorMiddle
        If GanttUiControls_DoubleDiffers(.TextFrame2.MarginLeft, 0) Then .TextFrame2.MarginLeft = 0
        If GanttUiControls_DoubleDiffers(.TextFrame2.MarginRight, 0) Then .TextFrame2.MarginRight = 0
        If GanttUiControls_DoubleDiffers(.TextFrame2.MarginTop, 0) Then .TextFrame2.MarginTop = 0
        If GanttUiControls_DoubleDiffers(.TextFrame2.MarginBottom, 0) Then .TextFrame2.MarginBottom = 0
        If labelCreated Then .TextFrame2.TextRange.text = labelText
        If GanttUiControls_DoubleDiffers(.TextFrame2.TextRange.font.size, 9) Then .TextFrame2.TextRange.font.size = 9
        If .TextFrame2.TextRange.font.bold <> msoTrue Then .TextFrame2.TextRange.font.bold = msoTrue
        If .TextFrame2.TextRange.font.fill.ForeColor.RGB <> RGB(0, 0, 0) Then .TextFrame2.TextRange.font.fill.ForeColor.RGB = RGB(0, 0, 0)
        If .TextFrame2.TextRange.ParagraphFormat.alignment <> msoAlignLeft Then .TextFrame2.TextRange.ParagraphFormat.alignment = msoAlignLeft
    End With

    If shpBg Is Nothing Then
        Set shpBg = ws.Shapes.AddShape(msoShapeRoundedRectangle, trackLeft, trackTop, trackWidth, trackHeight)
        shpBg.name = bgName
    End If

    With shpBg
        GanttUiControls_SetShapeGeometry shpBg, trackLeft, trackTop, trackWidth, trackHeight
        If .Visible <> msoTrue Then .Visible = msoTrue
        If GanttUiControls_DoubleDiffers(.Adjustments.item(1), 0.5) Then .Adjustments.item(1) = 0.5
        If CStr(.OnAction) <> macroName Then .OnAction = macroName
        If .Placement <> shapePlacement Then .Placement = shapePlacement
        If .fill.Visible <> msoTrue Then .fill.Visible = msoTrue
        If .Line.Visible <> msoTrue Then .Line.Visible = msoTrue
    End With

    knobTop = trackTop + ((trackHeight - knobSize) / 2)

    If shpKnob Is Nothing Then
        Set shpKnob = ws.Shapes.AddShape(msoShapeOval, trackLeft + 2, knobTop, knobSize, knobSize)
        shpKnob.name = knobName
    End If

    With shpKnob
        GanttUiControls_SetShapeGeometry shpKnob, .left, knobTop, knobSize, knobSize
        If .Visible <> msoTrue Then .Visible = msoTrue
        If CStr(.OnAction) <> macroName Then .OnAction = macroName
        If .Placement <> shapePlacement Then .Placement = shapePlacement
        If .fill.Visible <> msoTrue Then .fill.Visible = msoTrue
        If .Line.Visible <> msoTrue Then .Line.Visible = msoTrue
    End With

End Sub

' Reflète les cinq états courants du Gantt dans les curseurs et couleurs du bandeau sans modifier ces états.
Public Sub RefreshFixedHeaderToggleVisuals(ByVal ws As Worksheet)

    Dim perfScope As clsPerfScope

    Set perfScope = Profiler_BeginScope("RefreshFixedHeaderToggleVisuals", "Gantt UI")

    EnsureGanttViewInitialized

    RefreshFixedHeaderToggleVisual ws, BTN_VIEW_BG_NAME, BTN_VIEW_KNOB_NAME, (GetGanttViewMode() = GANTT_VIEW_SUMMARY)
    RefreshFixedHeaderTriToggleVisual ws, BTN_SCALE_BG_NAME, BTN_SCALE_KNOB_NAME, GetGanttTimelineScaleMode()
    RefreshFixedHeaderToggleVisual ws, BTN_CONSTRAINT_BG_NAME, BTN_CONSTRAINT_KNOB_NAME, GetGanttShowConstraints()
    RefreshFixedHeaderTriToggleVisual ws, BTN_CP_BG_NAME, BTN_CP_KNOB_NAME, GetGanttAnalyticsPathMode()
    RefreshFixedHeaderToggleVisual ws, BTN_CP_MULTI_BG_NAME, BTN_CP_MULTI_KNOB_NAME, IsCriticalPathMultiNetworkEnabled()

End Sub

' Actualise seulement le visuel du choix entre réseau unique et réseaux multiples depuis le réglage commun.
Public Sub GanttUiControls_RefreshCriticalPathMultiVisual(ByVal ws As Worksheet)

    If ws Is Nothing Then Exit Sub
    RefreshFixedHeaderToggleVisual ws, BTN_CP_MULTI_BG_NAME, BTN_CP_MULTI_KNOB_NAME, IsCriticalPathMultiNetworkEnabled()

End Sub

' Actualise seulement l'interrupteur d'affichage des contraintes depuis l'état Gantt courant.
Public Sub GanttUiControls_RefreshConstraintVisual(ByVal ws As Worksheet)

    If ws Is Nothing Then Exit Sub
    RefreshFixedHeaderToggleVisual ws, BTN_CONSTRAINT_BG_NAME, BTN_CONSTRAINT_KNOB_NAME, GetGanttShowConstraints()

End Sub

' Positionne et colore un interrupteur binaire existant en limitant les écritures Excel aux propriétés différentes.
Public Sub RefreshFixedHeaderToggleVisual( _
    ByVal ws As Worksheet, _
    ByVal bgName As String, _
    ByVal knobName As String, _
    ByVal isOn As Boolean)

    Dim shpBg As shape
    Dim shpKnob As shape
    Dim knobLeft As Double
    Dim knobTop As Double
    Dim onColor As Long

    onColor = RGB(68, 114, 196)

    On Error Resume Next
    Set shpBg = ws.Shapes(bgName)
    Set shpKnob = ws.Shapes(knobName)
    On Error GoTo 0

    If shpBg Is Nothing Then Exit Sub
    If shpKnob Is Nothing Then Exit Sub

    If isOn Then
        If shpBg.fill.ForeColor.RGB <> onColor Then shpBg.fill.ForeColor.RGB = onColor
        If shpBg.Line.ForeColor.RGB <> onColor Then shpBg.Line.ForeColor.RGB = onColor
        knobLeft = shpBg.left + shpBg.width - shpKnob.width - 2
    Else
        If shpBg.fill.ForeColor.RGB <> RGB(230, 230, 230) Then shpBg.fill.ForeColor.RGB = RGB(230, 230, 230)
        If shpBg.Line.ForeColor.RGB <> RGB(170, 170, 170) Then shpBg.Line.ForeColor.RGB = RGB(170, 170, 170)
        knobLeft = shpBg.left + 2
    End If

    If GanttUiControls_DoubleDiffers(shpBg.Line.weight, 1) Then shpBg.Line.weight = 1
    If shpBg.Shadow.Visible <> msoFalse Then shpBg.Shadow.Visible = msoFalse
    If shpKnob.fill.ForeColor.RGB <> RGB(255, 255, 255) Then shpKnob.fill.ForeColor.RGB = RGB(255, 255, 255)
    If shpKnob.Line.ForeColor.RGB <> RGB(150, 150, 150) Then shpKnob.Line.ForeColor.RGB = RGB(150, 150, 150)
    If GanttUiControls_DoubleDiffers(shpKnob.Line.weight, 0.75) Then shpKnob.Line.weight = 0.75
    If shpKnob.Shadow.Visible <> msoFalse Then shpKnob.Shadow.Visible = msoFalse
    If GanttUiControls_DoubleDiffers(shpKnob.left, knobLeft) Then shpKnob.left = knobLeft
    knobTop = shpBg.top + ((shpBg.height - shpKnob.height) / 2)
    If GanttUiControls_DoubleDiffers(shpKnob.top, knobTop) Then shpKnob.top = knobTop

End Sub

' Convertit les modes jour/semaine/mois ou aucun/critique/plus long en position gauche, centre ou droite du curseur.
Private Sub RefreshFixedHeaderTriToggleVisual( _
    ByVal ws As Worksheet, _
    ByVal bgName As String, _
    ByVal knobName As String, _
    ByVal modeValue As String)

    Dim normalizedMode As String
    Dim positionIndex As Long

    normalizedMode = UCase$(Trim$(modeValue))
    If bgName = BTN_SCALE_BG_NAME Then
        If normalizedMode <> GANTT_SCALE_WEEK And normalizedMode <> GANTT_SCALE_MONTH Then
            normalizedMode = GANTT_SCALE_DAY
        End If
    Else
        If normalizedMode <> GANTT_ANALYTICS_PATH_CP And normalizedMode <> GANTT_ANALYTICS_PATH_LP Then
            normalizedMode = GANTT_ANALYTICS_PATH_NONE
        End If
    End If

    Select Case normalizedMode
        Case GANTT_ANALYTICS_PATH_LP, GANTT_SCALE_MONTH
            positionIndex = 2
        Case GANTT_ANALYTICS_PATH_CP, GANTT_SCALE_WEEK
            positionIndex = 1
        Case Else
            positionIndex = 0
    End Select

    ThreePositionControl_Refresh ws, bgName, knobName, positionIndex

End Sub

' Applique l'une des trois positions à un contrôle existant et ajuste ses couleurs ; une position inconnue revient à la gauche.
Public Sub ThreePositionControl_Refresh( _
    ByVal ws As Worksheet, _
    ByVal bgName As String, _
    ByVal knobName As String, _
    ByVal positionIndex As Long)

    Dim shpBg As shape
    Dim shpKnob As shape
    Dim knobLeft As Double
    Dim knobTop As Double
    Dim onColor As Long

    If ws Is Nothing Then Exit Sub
    If positionIndex < 0 Or positionIndex > 2 Then positionIndex = 0

    onColor = RGB(68, 114, 196)

    On Error Resume Next
    Set shpBg = ws.Shapes(bgName)
    Set shpKnob = ws.Shapes(knobName)
    On Error GoTo 0

    If shpBg Is Nothing Then Exit Sub
    If shpKnob Is Nothing Then Exit Sub

    Select Case positionIndex
        Case 2
            knobLeft = shpBg.left + shpBg.width - shpKnob.width - 2
        Case 1
            knobLeft = shpBg.left + ((shpBg.width - shpKnob.width) / 2)
        Case Else
            knobLeft = shpBg.left + 2
    End Select

    If positionIndex = 0 Then
        If shpBg.fill.ForeColor.RGB <> RGB(230, 230, 230) Then shpBg.fill.ForeColor.RGB = RGB(230, 230, 230)
        If shpBg.Line.ForeColor.RGB <> RGB(170, 170, 170) Then shpBg.Line.ForeColor.RGB = RGB(170, 170, 170)
    Else
        If shpBg.fill.ForeColor.RGB <> onColor Then shpBg.fill.ForeColor.RGB = onColor
        If shpBg.Line.ForeColor.RGB <> onColor Then shpBg.Line.ForeColor.RGB = onColor
    End If

    If GanttUiControls_DoubleDiffers(shpBg.Line.weight, 1) Then shpBg.Line.weight = 1
    If shpBg.Shadow.Visible <> msoFalse Then shpBg.Shadow.Visible = msoFalse
    If shpKnob.fill.ForeColor.RGB <> RGB(255, 255, 255) Then shpKnob.fill.ForeColor.RGB = RGB(255, 255, 255)
    If shpKnob.Line.ForeColor.RGB <> RGB(150, 150, 150) Then shpKnob.Line.ForeColor.RGB = RGB(150, 150, 150)
    If GanttUiControls_DoubleDiffers(shpKnob.Line.weight, 0.75) Then shpKnob.Line.weight = 0.75
    If shpKnob.Shadow.Visible <> msoFalse Then shpKnob.Shadow.Visible = msoFalse
    If GanttUiControls_DoubleDiffers(shpKnob.left, knobLeft) Then shpKnob.left = knobLeft
    knobTop = shpBg.top + ((shpBg.height - shpKnob.height) / 2)
    If GanttUiControls_DoubleDiffers(shpKnob.top, knobTop) Then shpKnob.top = knobTop

End Sub

' Supprime exactement la forme nommée si elle existe, notamment pour retirer les commandes héritées.
Private Sub DeleteShapeIfExists(ByVal ws As Worksheet, ByVal shapeName As String)

    Dim shp As shape

    On Error Resume Next
    Set shp = ws.Shapes(shapeName)
    On Error GoTo 0

    If Not shp Is Nothing Then shp.Delete

End Sub

' Prépare un bouton d'action avec une largeur minimale, une liaison macro et les couleurs de sa catégorie. Le chemin actuel de préparation du bandeau ne l'utilise pas pour recréer les commandes du ruban.
Private Sub CreateOrUpdateGanttButton( _
    ByVal ws As Worksheet, _
    ByVal shpName As String, _
    ByVal captionText As String, _
    ByVal macroName As String, _
    ByVal leftPos As Double, _
    ByVal topPos As Double, _
    ByVal widthVal As Double, _
    ByVal heightVal As Double)

    Dim shp As shape
    Dim shapeCreated As Boolean

    Set shp = GetShapeIfExists(ws, shpName)

    If widthVal < 36 Then widthVal = 36

    If shp Is Nothing Then
        Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, leftPos, topPos, widthVal, heightVal)
        shp.name = shpName
        shapeCreated = True
    End If

    GanttUiControls_SetShapeGeometry shp, leftPos, topPos, widthVal, heightVal
    If shp.Visible <> msoTrue Then shp.Visible = msoTrue
    If CStr(shp.OnAction) <> macroName Then shp.OnAction = macroName

    With shp
        If GanttUiControls_DoubleDiffers(.Adjustments.item(1), 0.25) Then .Adjustments.item(1) = 0.25
        If .Placement <> xlMoveAndSize Then .Placement = xlMoveAndSize
        If .fill.Visible <> msoTrue Then .fill.Visible = msoTrue
        If .Line.Visible <> msoFalse Then .Line.Visible = msoFalse
        If .Shadow.Visible <> msoTrue Then .Shadow.Visible = msoTrue
        If GanttUiControls_DoubleDiffers(.Shadow.Blur, 6) Then .Shadow.Blur = 6
        If GanttUiControls_DoubleDiffers(.Shadow.OffsetX, 0) Then .Shadow.OffsetX = 0
        If GanttUiControls_DoubleDiffers(.Shadow.OffsetY, 1.5) Then .Shadow.OffsetY = 1.5
        If GanttUiControls_DoubleDiffers(.Shadow.Transparency, 0.45) Then .Shadow.Transparency = 0.45
    End With

    With shp.TextFrame2
        If shapeCreated Then .TextRange.text = captionText
        If GanttUiControls_DoubleDiffers(.TextRange.font.size, 10) Then .TextRange.font.size = 10
        If .TextRange.font.bold <> msoTrue Then .TextRange.font.bold = msoTrue
        If .VerticalAnchor <> msoAnchorMiddle Then .VerticalAnchor = msoAnchorMiddle
        If GanttUiControls_DoubleDiffers(.MarginLeft, 0) Then .MarginLeft = 0
        If GanttUiControls_DoubleDiffers(.MarginRight, 0) Then .MarginRight = 0
        If GanttUiControls_DoubleDiffers(.MarginTop, 0) Then .MarginTop = 0
        If GanttUiControls_DoubleDiffers(.MarginBottom, 0) Then .MarginBottom = 0
        If .TextRange.ParagraphFormat.alignment <> msoAlignCenter Then .TextRange.ParagraphFormat.alignment = msoAlignCenter
    End With

    Select Case shpName
        Case BTN_RESET_NAME
            If shp.fill.ForeColor.RGB <> RGB(96, 111, 128) Then shp.fill.ForeColor.RGB = RGB(96, 111, 128)
            If shp.TextFrame2.TextRange.font.fill.ForeColor.RGB <> RGB(255, 255, 255) Then shp.TextFrame2.TextRange.font.fill.ForeColor.RGB = RGB(255, 255, 255)

        Case BTN_SCENARIO_NAME, BTN_LOCK_NAME
            If shp.fill.ForeColor.RGB <> RGB(192, 0, 0) Then shp.fill.ForeColor.RGB = RGB(192, 0, 0)
            If shp.TextFrame2.TextRange.font.fill.ForeColor.RGB <> RGB(255, 255, 255) Then shp.TextFrame2.TextRange.font.fill.ForeColor.RGB = RGB(255, 255, 255)

        Case BTN_TEST_NAME
            If shp.fill.ForeColor.RGB <> RGB(112, 173, 71) Then shp.fill.ForeColor.RGB = RGB(112, 173, 71)
            If shp.TextFrame2.TextRange.font.fill.ForeColor.RGB <> RGB(255, 255, 255) Then shp.TextFrame2.TextRange.font.fill.ForeColor.RGB = RGB(255, 255, 255)
    End Select

End Sub

' Ajuste position et dimensions d'une commande seulement lorsque leur écart dépasse la tolérance prévue.
Private Sub GanttUiControls_SetShapeGeometry( _
    ByVal shp As shape, _
    ByVal expectedLeft As Double, _
    ByVal expectedTop As Double, _
    ByVal expectedWidth As Double, _
    ByVal expectedHeight As Double)

    If shp Is Nothing Then Exit Sub

    If GanttUiControls_DoubleDiffers(shp.left, expectedLeft) Then shp.left = expectedLeft
    If GanttUiControls_DoubleDiffers(shp.top, expectedTop) Then shp.top = expectedTop
    If GanttUiControls_DoubleDiffers(shp.width, expectedWidth) Then shp.width = expectedWidth
    If GanttUiControls_DoubleDiffers(shp.height, expectedHeight) Then shp.height = expectedHeight

End Sub

' Filtre les écarts numériques négligeables pour éviter des écritures répétées de géométrie ou de style sur les formes Excel.
Private Function GanttUiControls_DoubleDiffers( _
    ByVal actualValue As Double, _
    ByVal expectedValue As Double) As Boolean

    GanttUiControls_DoubleDiffers = _
        (Abs(actualValue - expectedValue) > GANTT_UI_GEOMETRY_TOLERANCE)

End Function

' Construit une variante compacte d'interrupteur entre deux cellules, avec un seul libellé et une action partagée par ses trois éléments.
Private Sub EnsureOrUpdateCompactToggleSwitch( _
    ByVal ws As Worksheet, _
    ByVal bgName As String, _
    ByVal knobName As String, _
    ByVal leftName As String, _
    ByVal leftCell As Range, _
    ByVal rightCell As Range, _
    ByVal leftText As String, _
    ByVal isOn As Boolean, _
    ByVal macroName As String)

    Dim shpBg As shape
    Dim shpKnob As shape
    Dim shpLeft As shape

    Dim groupLeft As Double
    Dim groupTop As Double
    Dim groupWidth As Double
    Dim groupHeight As Double

    Dim leftLabelWidth As Double
    Dim gapBeforeTrack As Double

    Dim trackWidth As Double
    Dim trackHeight As Double
    Dim knobSize As Double

    Dim trackLeft As Double
    Dim trackTop As Double
    Dim knobLeft As Double
    Dim knobTop As Double

    Set shpBg = GetShapeIfExists(ws, bgName)
    Set shpKnob = GetShapeIfExists(ws, knobName)
    Set shpLeft = GetShapeIfExists(ws, leftName)

    trackWidth = 28
    trackHeight = 14
    knobSize = 9

    groupLeft = leftCell.left + 4
    groupTop = leftCell.top + 2
    groupWidth = (rightCell.left + rightCell.width) - groupLeft - 2
    groupHeight = leftCell.height - 4

    gapBeforeTrack = 4
    leftLabelWidth = groupWidth - trackWidth - gapBeforeTrack
    If leftLabelWidth < 26 Then leftLabelWidth = 26

    trackLeft = groupLeft + leftLabelWidth + gapBeforeTrack
    trackTop = groupTop + ((groupHeight - trackHeight) / 2)
    knobTop = trackTop + ((trackHeight - knobSize) / 2)

    If isOn Then
        knobLeft = trackLeft + trackWidth - knobSize - 2
    Else
        knobLeft = trackLeft + 2
    End If

    If shpBg Is Nothing Then
        Set shpBg = ws.Shapes.AddShape(msoShapeRoundedRectangle, trackLeft, trackTop, trackWidth, trackHeight)
    End If

    If shpKnob Is Nothing Then
        Set shpKnob = ws.Shapes.AddShape(msoShapeOval, knobLeft, knobTop, knobSize, knobSize)
    End If

    If shpLeft Is Nothing Then
        Set shpLeft = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, groupLeft, groupTop, leftLabelWidth, groupHeight)
    End If

    shpBg.name = bgName
    shpKnob.name = knobName
    shpLeft.name = leftName

    With shpBg
        .left = trackLeft
        .top = trackTop
        .width = trackWidth
        .height = trackHeight
        .Adjustments.item(1) = 0.5
        .OnAction = macroName
        .Placement = xlMoveAndSize
        .fill.ForeColor.RGB = RGB(230, 230, 230)
        .Line.ForeColor.RGB = RGB(170, 170, 170)
        .Line.weight = 0.75
        .Shadow.Visible = msoFalse
    End With

    With shpKnob
        .left = knobLeft
        .top = knobTop
        .width = knobSize
        .height = knobSize
        .OnAction = macroName
        .Placement = xlMoveAndSize
        .fill.ForeColor.RGB = RGB(255, 255, 255)
        .Line.ForeColor.RGB = RGB(150, 150, 150)
        .Line.weight = 0.5
        .Shadow.Visible = msoFalse
    End With

    With shpLeft
        .left = groupLeft
        .top = groupTop
        .width = leftLabelWidth
        .height = groupHeight
        .Line.Visible = msoFalse
        .fill.Visible = msoFalse
        .OnAction = macroName
        .Placement = xlMoveAndSize
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.MarginLeft = 0
        .TextFrame2.MarginRight = 0
        .TextFrame2.MarginTop = 0
        .TextFrame2.MarginBottom = 0
        .TextFrame2.TextRange.text = leftText
        .TextFrame2.TextRange.font.size = 8.5
        .TextFrame2.TextRange.font.bold = msoTrue
        .TextFrame2.TextRange.ParagraphFormat.alignment = msoAlignLeft
    End With

    If isOn Then
        shpLeft.TextFrame2.TextRange.font.fill.ForeColor.RGB = RGB(90, 90, 90)
    Else
        shpLeft.TextFrame2.TextRange.font.fill.ForeColor.RGB = RGB(68, 114, 196)
    End If

End Sub

' Renvoie une forme par son nom, ou une référence absente sans faire remonter l'erreur Excel.
Private Function GetShapeIfExists(ByVal ws As Worksheet, ByVal shapeName As String) As shape

    On Error Resume Next
    Set GetShapeIfExists = ws.Shapes(shapeName)
    On Error GoTo 0

End Function

' Prépare la variante d'interrupteur à deux libellés, en calculant leur placement selon le type de contrôle et en colorant l'option active.
Private Sub EnsureOrUpdateToggleSwitch( _
    ByVal ws As Worksheet, _
    ByVal bgName As String, _
    ByVal knobName As String, _
    ByVal leftName As String, _
    ByVal rightName As String, _
    ByVal leftCell As Range, _
    ByVal rightCell As Range, _
    ByVal leftText As String, _
    ByVal rightText As String, _
    ByVal isOn As Boolean, _
    ByVal macroName As String)

    Dim shpBg As shape
    Dim shpKnob As shape
    Dim shpLeft As shape
    Dim shpRight As shape

    Dim groupLeft As Double
    Dim groupTop As Double
    Dim groupHeight As Double

    Dim leftLabelWidth As Double
    Dim rightLabelWidth As Double
    Dim gapBeforeTrack As Double
    Dim gapAfterTrack As Double

    Dim trackWidth As Double
    Dim trackHeight As Double
    Dim knobSize As Double

    Dim trackLeft As Double
    Dim trackTop As Double
    Dim knobLeft As Double
    Dim knobTop As Double

    Set shpBg = GetShapeIfExists(ws, bgName)
    Set shpKnob = GetShapeIfExists(ws, knobName)
    Set shpLeft = GetShapeIfExists(ws, leftName)
    Set shpRight = GetShapeIfExists(ws, rightName)

    trackWidth = 42
    trackHeight = 20
    knobSize = 14

    If bgName = BTN_CP_BG_NAME Then
        groupLeft = leftCell.left + 20
        leftLabelWidth = 88
        rightLabelWidth = 24
        gapBeforeTrack = 10
        gapAfterTrack = 8

    ElseIf bgName = BTN_SCALE_BG_NAME Then
        groupLeft = leftCell.left + 80
        leftLabelWidth = 26
        rightLabelWidth = 40
        gapBeforeTrack = 10
        gapAfterTrack = 8

    Else
        groupLeft = leftCell.left + 10
        leftLabelWidth = 34
        rightLabelWidth = 42
        gapBeforeTrack = 8
        gapAfterTrack = 8
    End If

    groupTop = leftCell.top + 2
    groupHeight = leftCell.height - 4

    trackLeft = groupLeft + leftLabelWidth + gapBeforeTrack
    trackTop = groupTop + ((groupHeight - trackHeight) / 2)
    knobTop = trackTop + ((trackHeight - knobSize) / 2)

    If isOn Then
        knobLeft = trackLeft + trackWidth - knobSize - 3
    Else
        knobLeft = trackLeft + 3
    End If

    If shpBg Is Nothing Then
        Set shpBg = ws.Shapes.AddShape(msoShapeRoundedRectangle, trackLeft, trackTop, trackWidth, trackHeight)
    End If

    If shpKnob Is Nothing Then
        Set shpKnob = ws.Shapes.AddShape(msoShapeOval, knobLeft, knobTop, knobSize, knobSize)
    End If

    If shpLeft Is Nothing Then
        Set shpLeft = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, groupLeft, groupTop, leftLabelWidth, groupHeight)
    End If

    If shpRight Is Nothing Then
        Set shpRight = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, trackLeft + trackWidth + gapAfterTrack, groupTop, rightLabelWidth, groupHeight)
    End If

    shpBg.name = bgName
    shpKnob.name = knobName
    shpLeft.name = leftName
    shpRight.name = rightName

    FormatToggleTrack shpBg, trackLeft, trackTop, macroName
    FormatToggleKnob shpKnob, knobLeft, knobTop, macroName
    FormatToggleLabel shpLeft, groupLeft, groupTop, leftLabelWidth, groupHeight, leftText, macroName
    FormatToggleLabel shpRight, trackLeft + trackWidth + gapAfterTrack, groupTop, rightLabelWidth, groupHeight, rightText, macroName

    If isOn Then
        shpRight.TextFrame2.TextRange.font.fill.ForeColor.RGB = RGB(68, 114, 196)
        shpLeft.TextFrame2.TextRange.font.fill.ForeColor.RGB = RGB(90, 90, 90)
    Else
        shpLeft.TextFrame2.TextRange.font.fill.ForeColor.RGB = RGB(68, 114, 196)
        shpRight.TextFrame2.TextRange.font.fill.ForeColor.RGB = RGB(90, 90, 90)
    End If

End Sub

' Applique à une piste de la variante à deux libellés ses dimensions fixes, son aspect gris et son action de clic.
Private Sub FormatToggleTrack( _
    ByVal shp As shape, _
    ByVal leftPos As Double, _
    ByVal topPos As Double, _
    ByVal macroName As String)

    With shp
        .left = leftPos
        .top = topPos
        .width = 42
        .height = 20
        .Adjustments.item(1) = 0.5
        .OnAction = macroName
        .Placement = xlMoveAndSize
        .fill.ForeColor.RGB = RGB(230, 230, 230)
        .Line.ForeColor.RGB = RGB(170, 170, 170)
        .Line.weight = 1
        .Shadow.Visible = msoFalse
    End With

End Sub

' Met en forme le curseur de la variante à deux libellés avec taille fixe, ombre et liaison à la macro commune.
Private Sub FormatToggleKnob( _
    ByVal shp As shape, _
    ByVal leftPos As Double, _
    ByVal topPos As Double, _
    ByVal macroName As String)

    With shp
        .left = leftPos
        .top = topPos
        .width = 14
        .height = 14
        .OnAction = macroName
        .Placement = xlMoveAndSize
        .fill.ForeColor.RGB = RGB(255, 255, 255)
        .Line.ForeColor.RGB = RGB(150, 150, 150)
        .Line.weight = 0.75
        .Shadow.Visible = msoTrue
        .Shadow.Blur = 4
        .Shadow.OffsetX = 0
        .Shadow.OffsetY = 1
        .Shadow.Transparency = 0.45
    End With

End Sub

' Place un libellé de commande transparent et cliquable avec sa typographie et son texte.
Private Sub FormatToggleLabel( _
    ByVal shp As shape, _
    ByVal leftPos As Double, _
    ByVal topPos As Double, _
    ByVal widthVal As Double, _
    ByVal heightVal As Double, _
    ByVal labelText As String, _
    ByVal macroName As String)

    With shp
        .left = leftPos
        .top = topPos
        .width = widthVal
        .height = heightVal
        .Line.Visible = msoFalse
        .fill.Visible = msoFalse
        .OnAction = macroName
        .Placement = xlMoveAndSize
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.MarginLeft = 0
        .TextFrame2.MarginRight = 0
        .TextFrame2.MarginTop = 0
        .TextFrame2.MarginBottom = 0
        .TextFrame2.TextRange.text = labelText
        .TextFrame2.TextRange.font.size = 9.5
        .TextFrame2.TextRange.font.bold = msoTrue
        .TextFrame2.TextRange.ParagraphFormat.alignment = msoAlignCenter
    End With

End Sub


