Attribute VB_Name = "mod_GanttTimelineGeometry"
Option Explicit

' Nom et mission : mod_GanttTimelineGeometry convertit les dates du planning en périodes et coordonnées horizontales du Gantt.
' Responsabilité : il définit les bornes des jours, semaines et mois, la position des dates dans ces périodes et la projection géométrique conservée pour une session de rendu.
' Entrées : dates du projet et des tâches, échelle courante, positions et largeurs des colonnes de la feuille Gantt.
' Sorties : bornes de périodes, nombres de colonnes temporelles, libellés localisés et coordonnées ou largeurs exprimées en points Excel.
' Interactions : l'état de vue fournit l'échelle, le catalogue fournit les libellés et les moteurs de rendu consomment les coordonnées calculées.
' Limites : il ne dessine aucune forme et ne modifie pas les dates métier ; certaines fonctions lisent la feuille, la projection en mémoire devant être ouverte puis libérée par le rendu.


'===============================================================================
' DOMAINE / DOMAIN : Gantt
'
' FR
' Fournit les calculs purs de geometrie et de positionnement du domaine.
' Ne cree aucune shape et ne decide aucun workflow.
'
' EN
' Provides pure domain geometry and positioning calculations.
' Creates no shape and decides no workflow.
'
' CONTRATS / CONTRACTS : IsAggregatedScaleMode, GetIsoWeekMonday, GetIsoWeekLabel, Gantt_FormatMonthShort, Gantt_FormatMonthYear, GetIsoWeekYear, GetScalePeriodStart, GetScalePeriodFinish
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


' Pure timeline/date/slot geometry helpers extracted from mod_Gantt.
' Keep formulas and rounding identical to the legacy renderer.
'=====================================================

Private Const FIRST_TIMELINE_COL As Long = 11
Private Const HEADER_ROW_2 As Long = 4
Private Const GANTT_SCALE_WEEK As String = "WEEK"
Private Const GANTT_SCALE_MONTH As String = "MONTH"

Private gTimelineProjectionActive As Boolean
Private gTimelineProjectionSignature As String
Private gTimelineSlotCount As Long
Private gTimelineSlotLeft() As Double
Private gTimelineSlotWidth() As Double

' Indique si une colonne temporelle représente actuellement une semaine, pour choisir les règles de positionnement correspondantes.
Private Function IsWeekScaleMode() As Boolean

    IsWeekScaleMode = (GetGanttTimelineScaleMode() = GANTT_SCALE_WEEK)

End Function

' Indique si l'échelle active regroupe les dates par mois.
Private Function IsMonthScaleMode() As Boolean

    IsMonthScaleMode = (GetGanttTimelineScaleMode() = GANTT_SCALE_MONTH)

End Function

' Distingue les vues semaine ou mois de la vue journalière pour adapter bornes et interpolation des dates.
Public Function IsAggregatedScaleMode() As Boolean

    IsAggregatedScaleMode = (GetGanttTimelineScaleMode() = GANTT_SCALE_WEEK Or GetGanttTimelineScaleMode() = GANTT_SCALE_MONTH)

End Function

' Ramène une date au lundi de sa semaine, y compris lorsque ce lundi appartient au mois ou à l'année précédente.
Public Function GetIsoWeekMonday(ByVal anyDate As Date) As Date

    GetIsoWeekMonday = CDate(anyDate - Weekday(anyDate, vbMonday) + 1)

End Function

' Fournit le libellé localisé de la semaine ISO à afficher dans la chronologie.
Public Function GetIsoWeekLabel(ByVal anyDate As Date) As String

    GetIsoWeekLabel = Gantt_FormatWeekLabel(anyDate)

End Function

' Compose le préfixe de semaine dans la langue Gantt et le numéro ISO sur deux chiffres.
Private Function Gantt_FormatWeekLabel(ByVal anyDate As Date) As String

    Gantt_FormatWeekLabel = _
        TextCatalog_Get("GANTT.TIMELINE.WEEK_PREFIX", Gantt_CurrentLanguage()) & _
        Format$(WorksheetFunction.IsoWeekNum(anyDate), "00")

End Function

' Choisit l'abréviation du mois dans le catalogue de la langue Gantt, sans dépendre de la langue d'Excel.
Public Function Gantt_FormatMonthShort(ByVal anyDate As Date) As String

    Select Case Month(anyDate)
        Case 1: Gantt_FormatMonthShort = TextCatalog_Get("GANTT.TIMELINE.MONTH.M01", Gantt_CurrentLanguage())
        Case 2: Gantt_FormatMonthShort = TextCatalog_Get("GANTT.TIMELINE.MONTH.M02", Gantt_CurrentLanguage())
        Case 3: Gantt_FormatMonthShort = TextCatalog_Get("GANTT.TIMELINE.MONTH.M03", Gantt_CurrentLanguage())
        Case 4: Gantt_FormatMonthShort = TextCatalog_Get("GANTT.TIMELINE.MONTH.M04", Gantt_CurrentLanguage())
        Case 5: Gantt_FormatMonthShort = TextCatalog_Get("GANTT.TIMELINE.MONTH.M05", Gantt_CurrentLanguage())
        Case 6: Gantt_FormatMonthShort = TextCatalog_Get("GANTT.TIMELINE.MONTH.M06", Gantt_CurrentLanguage())
        Case 7: Gantt_FormatMonthShort = TextCatalog_Get("GANTT.TIMELINE.MONTH.M07", Gantt_CurrentLanguage())
        Case 8: Gantt_FormatMonthShort = TextCatalog_Get("GANTT.TIMELINE.MONTH.M08", Gantt_CurrentLanguage())
        Case 9: Gantt_FormatMonthShort = TextCatalog_Get("GANTT.TIMELINE.MONTH.M09", Gantt_CurrentLanguage())
        Case 10: Gantt_FormatMonthShort = TextCatalog_Get("GANTT.TIMELINE.MONTH.M10", Gantt_CurrentLanguage())
        Case 11: Gantt_FormatMonthShort = TextCatalog_Get("GANTT.TIMELINE.MONTH.M11", Gantt_CurrentLanguage())
        Case 12: Gantt_FormatMonthShort = TextCatalog_Get("GANTT.TIMELINE.MONTH.M12", Gantt_CurrentLanguage())
    End Select

End Function

' Associe l'abréviation localisée du mois à son année pour les en-têtes temporels.
Public Function Gantt_FormatMonthYear(ByVal anyDate As Date) As String

    Gantt_FormatMonthYear = Gantt_FormatMonthShort(anyDate) & " " & CStr(Year(anyDate))

End Function

' Détermine l'année ISO d'une semaine à partir de son jeudi, afin de traiter correctement les semaines à cheval sur deux années.
Public Function GetIsoWeekYear(ByVal anyDate As Date) As Long

    Dim thursdayDate As Date

    thursdayDate = GetIsoWeekMonday(anyDate) + 3
    GetIsoWeekYear = Year(thursdayDate)

End Function

' Retrouve le premier jour du mois contenant la date fournie.
Private Function GetMonthStart(ByVal anyDate As Date) As Date

    GetMonthStart = DateSerial(Year(anyDate), Month(anyDate), 1)

End Function

' Retrouve le dernier jour du mois contenant la date, quelle que soit la longueur de ce mois.
Private Function GetMonthFinish(ByVal anyDate As Date) As Date

    GetMonthFinish = DateSerial(Year(anyDate), Month(anyDate) + 1, 0)

End Function

' Choisit le début de la période visible contenant une date : le jour lui-même, le lundi ou le premier du mois.
Public Function GetScalePeriodStart(ByVal anyDate As Date) As Date

    If IsWeekScaleMode() Then
        GetScalePeriodStart = GetIsoWeekMonday(anyDate)
    ElseIf IsMonthScaleMode() Then
        GetScalePeriodStart = GetMonthStart(anyDate)
    Else
        GetScalePeriodStart = anyDate
    End If

End Function

' Choisit la fin de la période visible contenant une date : le jour lui-même, le dimanche ou le dernier du mois.
Public Function GetScalePeriodFinish(ByVal anyDate As Date) As Date

    If IsWeekScaleMode() Then
        GetScalePeriodFinish = GetIsoWeekMonday(anyDate) + 6
    ElseIf IsMonthScaleMode() Then
        GetScalePeriodFinish = GetMonthFinish(anyDate)
    Else
        GetScalePeriodFinish = anyDate
    End If

End Function

' Étend un début de projet renseigné au lundi de sa semaine pour couvrir la première période entière.
Private Function GetWeekScaleProjectStart(ByVal rawProjectStart As Variant) As Variant

    If Not HasValue(rawProjectStart) Then Exit Function
    GetWeekScaleProjectStart = GetIsoWeekMonday(CDate(rawProjectStart))

End Function

' Étend une fin de projet renseignée au dimanche de sa semaine.
Private Function GetWeekScaleProjectFinish(ByVal rawProjectFinish As Variant) As Variant

    If Not HasValue(rawProjectFinish) Then Exit Function
    GetWeekScaleProjectFinish = GetIsoWeekMonday(CDate(rawProjectFinish)) + 6

End Function

' Aligne le début affiché du projet sur la première borne de l'échelle courante, sans inventer de date lorsqu'elle manque.
Public Function GetScaleProjectStart(ByVal rawProjectStart As Variant) As Variant

    If Not HasValue(rawProjectStart) Then Exit Function
    GetScaleProjectStart = GetScalePeriodStart(CDate(rawProjectStart))

End Function

' Aligne la fin affichée du projet sur la dernière borne de la période courante.
Public Function GetScaleProjectFinish(ByVal rawProjectFinish As Variant) As Variant

    If Not HasValue(rawProjectFinish) Then Exit Function
    GetScaleProjectFinish = GetScalePeriodFinish(CDate(rawProjectFinish))

End Function

' Déduit la dernière date couverte à partir du début et du nombre de colonnes temporelles, selon l'échelle jour, semaine ou mois.
Public Function GetScaleProjectFinishFromSlots(ByVal projectStart As Variant, ByVal slotCount As Long) As Date

    If IsWeekScaleMode() Then
        GetScaleProjectFinishFromSlots = CDate(projectStart) + ((slotCount - 1) * 7) + 6
    ElseIf IsMonthScaleMode() Then
        GetScaleProjectFinishFromSlots = GetMonthFinish(DateAdd("m", slotCount - 1, CDate(projectStart)))
    Else
        GetScaleProjectFinishFromSlots = CDate(CDbl(projectStart) + slotCount - 1)
    End If

End Function

' Détermine si les deux dates d'une tâche restent dans une même semaine ou un même mois ; ne traite pas la vue journalière comme un regroupement.
Private Function IsTaskContainedInSingleScalePeriod(ByVal startVal As Variant, ByVal finishVal As Variant) As Boolean

    If Not HasValue(startVal) Then Exit Function
    If Not HasValue(finishVal) Then Exit Function

    If IsWeekScaleMode() Then
        IsTaskContainedInSingleScalePeriod = (GetIsoWeekMonday(CDate(startVal)) = GetIsoWeekMonday(CDate(finishVal)))
    ElseIf IsMonthScaleMode() Then
        IsTaskContainedInSingleScalePeriod = (GetMonthStart(CDate(startVal)) = GetMonthStart(CDate(finishVal)))
    End If

End Function

' Compte les périodes à afficher entre les bornes du projet, bornes incluses ; rend zéro pour des dates absentes ou inversées.
Public Function GetTimelineSlotCount(ByVal projectStart As Variant, ByVal projectFinish As Variant) As Long

    Dim startVal As Date
    Dim finishVal As Date

    If Not HasValue(projectStart) Then Exit Function
    If Not HasValue(projectFinish) Then Exit Function

    startVal = CDate(projectStart)
    finishVal = CDate(projectFinish)

    If finishVal < startVal Then Exit Function

    If IsWeekScaleMode() Then
        GetTimelineSlotCount = CLng(DateDiff("ww", GetIsoWeekMonday(startVal), GetIsoWeekMonday(finishVal), vbMonday, vbFirstFourDays)) + 1
    ElseIf IsMonthScaleMode() Then
        GetTimelineSlotCount = CLng(DateDiff("m", GetMonthStart(startVal), GetMonthStart(finishVal))) + 1
    Else
        GetTimelineSlotCount = CLng(finishVal - startVal + 1)
    End If

End Function

' Calcule le décalage de période d'une date par rapport au début du projet, avec un index partant de zéro et une valeur négative pour une date antérieure.
Private Function GetTimelineSlotIndex(ByVal projectStart As Variant, ByVal anyDate As Variant) As Long

    Dim startVal As Date
    Dim dateVal As Date

    If Not HasValue(projectStart) Then
        GetTimelineSlotIndex = -1
        Exit Function
    End If

    If Not HasValue(anyDate) Then
        GetTimelineSlotIndex = -1
        Exit Function
    End If

    startVal = CDate(projectStart)
    dateVal = CDate(anyDate)

    If IsWeekScaleMode() Then
        GetTimelineSlotIndex = CLng(DateDiff("ww", GetIsoWeekMonday(startVal), GetIsoWeekMonday(dateVal), vbMonday, vbFirstFourDays))
    ElseIf IsMonthScaleMode() Then
        GetTimelineSlotIndex = CLng(DateDiff("m", GetMonthStart(startVal), GetMonthStart(dateVal)))
    Else
        GetTimelineSlotIndex = CLng(CDbl(dateVal) - CDbl(startVal))
    End If

End Function

' Ramène un début de tâche au début de sa période pour les vues regroupées, en conservant la date originale en vue jour.
Public Function GetRenderStartForCurrentScale(ByVal startVal As Variant) As Variant

    If Not HasValue(startVal) Then Exit Function

    If IsAggregatedScaleMode() Then
        GetRenderStartForCurrentScale = GetScalePeriodStart(CDate(startVal))
    Else
        GetRenderStartForCurrentScale = startVal
    End If

End Function

' Étend une fin de tâche à la fin de sa période en vue regroupée, sans modifier la valeur en vue jour.
Public Function GetRenderFinishForCurrentScale(ByVal finishVal As Variant) As Variant

    If Not HasValue(finishVal) Then Exit Function

    If IsAggregatedScaleMode() Then
        GetRenderFinishForCurrentScale = GetScalePeriodFinish(CDate(finishVal))
    Else
        GetRenderFinishForCurrentScale = finishVal
    End If

End Function

' Demande la coordonnée horizontale du début de journée pour une date de tâche.
Private Function TimelineDateStartX( _
    ByVal ws As Worksheet, _
    ByVal projectStart As Variant, _
    ByVal taskDate As Variant) As Double

    TimelineDateStartX = TimelineDateX(ws, projectStart, taskDate, False)

End Function

' Demande la coordonnée horizontale située après la journée de fin pour rendre la durée inclusive.
Private Function TimelineDateFinishX( _
    ByVal ws As Worksheet, _
    ByVal projectStart As Variant, _
    ByVal taskDate As Variant) As Double

    TimelineDateFinishX = TimelineDateX(ws, projectStart, taskDate, True)

End Function

' Calcule le milieu de l'intervalle graphique entre deux dates, uniquement si sa largeur est positive.
Public Function TimelineDateRangeMidX( _
    ByVal ws As Worksheet, _
    ByVal projectStart As Variant, _
    ByVal startVal As Variant, _
    ByVal finishVal As Variant) As Double

    Dim leftX As Double
    Dim rightX As Double

    If Not HasValue(startVal) Then Exit Function
    If Not HasValue(finishVal) Then Exit Function

    leftX = TimelineDateStartX(ws, projectStart, startVal)
    rightX = TimelineDateFinishX(ws, projectStart, finishVal)

    If rightX <= leftX Then Exit Function

    TimelineDateRangeMidX = leftX + ((rightX - leftX) / 2)

End Function

' Convertit une date en coordonnée horizontale en utilisant la projection de session si elle convient, sinon les colonnes physiques. En semaine ou mois, conserve la position du jour à l'intérieur de la colonne.
Private Function TimelineDateX( _
    ByVal ws As Worksheet, _
    ByVal projectStart As Variant, _
    ByVal taskDate As Variant, _
    ByVal isFinishSide As Boolean) As Double

    Dim perfScope As clsPerfScope

    Dim targetCol As Long
    Dim cellLeft As Double
    Dim cellWidth As Double
    Dim dateVal As Date
    Dim periodStart As Date
    Dim periodDays As Long
    Dim offsetDays As Double

    Set perfScope = Profiler_BeginScope("TimelineDateX", "Timeline Geometry")

    If ws Is Nothing Then Exit Function
    If Not HasValue(projectStart) Then Exit Function
    If Not HasValue(taskDate) Then Exit Function

    If GanttTimelineProjection_IsActive(projectStart) Then
        TimelineDateX = GanttTimelineProjection_DateX(projectStart, taskDate, isFinishSide)
        Exit Function
    End If

    targetCol = TimelineColumnFromHeaderDate_Exact(ws, projectStart, taskDate)
    If targetCol < FIRST_TIMELINE_COL Then Exit Function

    cellLeft = ws.cells(HEADER_ROW_2, targetCol).Left
    cellWidth = ws.cells(HEADER_ROW_2, targetCol).Width

    If Not IsAggregatedScaleMode() Then
        If isFinishSide Then
            TimelineDateX = cellLeft + cellWidth
        Else
            TimelineDateX = cellLeft
        End If
        Exit Function
    End If

    dateVal = CDate(taskDate)

    If IsWeekScaleMode() Then
        periodStart = GetIsoWeekMonday(dateVal)
        periodDays = 7
    ElseIf IsMonthScaleMode() Then
        periodStart = GetMonthStart(dateVal)
        periodDays = Day(DateSerial(Year(periodStart), Month(periodStart) + 1, 0))
    Else
        periodStart = dateVal
        periodDays = 1
    End If

    offsetDays = CDbl(DateDiff("d", periodStart, dateVal))
    If isFinishSide Then offsetDays = offsetDays + 1

    If offsetDays < 0 Then offsetDays = 0
    If offsetDays > periodDays Then offsetDays = periodDays

    TimelineDateX = cellLeft + (cellWidth * (offsetDays / periodDays))

End Function


' Capture une fois les positions et largeurs des colonnes temporelles pour éviter de relire Excel à chaque tâche pendant le rendu.
Public Sub GanttTimelineProjection_Begin( _
    ByVal ws As Worksheet, _
    ByVal projectStart As Variant, _
    ByVal slotCount As Long)

    Dim perfScope As clsPerfScope
    Dim i As Long
    Dim colIndex As Long

    Set perfScope = Profiler_BeginScope("GanttTimelineProjection_Begin", "Timeline Projection")

    gTimelineProjectionActive = False
    gTimelineProjectionSignature = vbNullString
    gTimelineSlotCount = 0
    Erase gTimelineSlotLeft
    Erase gTimelineSlotWidth

    If ws Is Nothing Then Exit Sub
    If Not HasValue(projectStart) Then Exit Sub
    If slotCount < 1 Then Exit Sub

    ReDim gTimelineSlotLeft(0 To slotCount - 1)
    ReDim gTimelineSlotWidth(0 To slotCount - 1)

    For i = 0 To slotCount - 1
        colIndex = FIRST_TIMELINE_COL + i
        gTimelineSlotLeft(i) = ws.Cells(HEADER_ROW_2, colIndex).Left
        gTimelineSlotWidth(i) = ws.Cells(HEADER_ROW_2, colIndex).Width
    Next i

    gTimelineSlotCount = slotCount
    gTimelineProjectionSignature = GanttTimelineProjection_Signature(projectStart)
    gTimelineProjectionActive = True

    Profiler_RecordOperation "GanttTimelineProjectionSlotReads", slotCount, 0#

End Sub


' Désactive la projection de session et libère ses tableaux de coordonnées pour empêcher leur réutilisation hors de ce rendu.
Public Sub GanttTimelineProjection_End()

    gTimelineProjectionActive = False
    gTimelineProjectionSignature = vbNullString
    gTimelineSlotCount = 0
    Erase gTimelineSlotLeft
    Erase gTimelineSlotWidth

End Sub


' Fournit la largeur mémorisée de la période contenant une date, uniquement si la projection correspond au début de projet et à l'échelle courants.
Public Function GanttTimelineProjection_SlotWidth( _
    ByVal projectStart As Variant, _
    ByVal taskDate As Variant) As Double

    Dim slotIndex As Long

    If Not GanttTimelineProjection_IsActive(projectStart) Then Exit Function
    slotIndex = GetTimelineSlotIndex(projectStart, taskDate)
    If slotIndex < 0 Or slotIndex >= gTimelineSlotCount Then Exit Function

    GanttTimelineProjection_SlotWidth = gTimelineSlotWidth(slotIndex)

End Function


' Vérifie qu'une projection est ouverte et que sa signature correspond au contexte temporel demandé.
Private Function GanttTimelineProjection_IsActive(ByVal projectStart As Variant) As Boolean

    If Not gTimelineProjectionActive Then Exit Function
    GanttTimelineProjection_IsActive = (gTimelineProjectionSignature = GanttTimelineProjection_Signature(projectStart))

End Function


' Identifie une projection par son échelle, son début de projet et son nombre de périodes ; cette signature ne mesure pas les largeurs physiques des colonnes.
Private Function GanttTimelineProjection_Signature(ByVal projectStart As Variant) As String

    If Not HasValue(projectStart) Then Exit Function
    GanttTimelineProjection_Signature = GetGanttTimelineScaleMode() & "|" & CStr(CDbl(projectStart)) & "|" & CStr(gTimelineSlotCount)

End Function


' Calcule la position d'une date depuis les coordonnées en mémoire, avec une interpolation journalière dans les périodes regroupées et une fin de journée inclusive.
Private Function GanttTimelineProjection_DateX( _
    ByVal projectStart As Variant, _
    ByVal taskDate As Variant, _
    ByVal isFinishSide As Boolean) As Double

    Dim slotIndex As Long
    Dim cellLeft As Double
    Dim cellWidth As Double
    Dim dateVal As Date
    Dim periodStart As Date
    Dim periodDays As Long
    Dim offsetDays As Double

    If Not HasValue(projectStart) Then Exit Function
    If Not HasValue(taskDate) Then Exit Function

    slotIndex = GetTimelineSlotIndex(projectStart, taskDate)
    If slotIndex < 0 Or slotIndex >= gTimelineSlotCount Then Exit Function

    cellLeft = gTimelineSlotLeft(slotIndex)
    cellWidth = gTimelineSlotWidth(slotIndex)

    If Not IsAggregatedScaleMode() Then
        If isFinishSide Then
            GanttTimelineProjection_DateX = cellLeft + cellWidth
        Else
            GanttTimelineProjection_DateX = cellLeft
        End If
        Profiler_RecordOperation "GanttTimelineProjectionMemoryX", 1, 0#
        Exit Function
    End If

    dateVal = CDate(taskDate)

    If IsWeekScaleMode() Then
        periodStart = GetIsoWeekMonday(dateVal)
        periodDays = 7
    ElseIf IsMonthScaleMode() Then
        periodStart = GetMonthStart(dateVal)
        periodDays = Day(DateSerial(Year(periodStart), Month(periodStart) + 1, 0))
    Else
        periodStart = dateVal
        periodDays = 1
    End If

    offsetDays = CDbl(DateDiff("d", periodStart, dateVal))
    If isFinishSide Then offsetDays = offsetDays + 1

    If offsetDays < 0 Then offsetDays = 0
    If offsetDays > periodDays Then offsetDays = periodDays

    GanttTimelineProjection_DateX = cellLeft + (cellWidth * (offsetDays / periodDays))
    Profiler_RecordOperation "GanttTimelineProjectionMemoryX", 1, 0#

End Function

' Fournit le bord droit situé juste après le dernier jour de la tâche.
Public Function TimelineRightAfterFinish( _
    ByVal ws As Worksheet, _
    ByVal projectStart As Variant, _
    ByVal taskFinish As Variant) As Double

    TimelineRightAfterFinish = TimelineDateFinishX(ws, projectStart, taskFinish)

End Function

' Expose le même bord droit inclusif que TimelineRightAfterFinish aux appelants utilisant ce nom.
Public Function TimelineRight( _
    ByVal ws As Worksheet, _
    ByVal projectStart As Variant, _
    ByVal taskFinish As Variant) As Double

    TimelineRight = TimelineRightAfterFinish(ws, projectStart, taskFinish)

End Function

' Traduit le décalage temporel d'une date en numéro de colonne et ramène une date antérieure au projet à la première colonne.
Private Function GetTimelineTargetCol( _
    ByVal projectStart As Variant, _
    ByVal taskDate As Variant) As Long

    Dim slotOffset As Long

    If Not HasValue(projectStart) Then Exit Function
    If Not HasValue(taskDate) Then Exit Function

    slotOffset = GetTimelineSlotIndex(projectStart, taskDate)

    If slotOffset < 0 Then
        GetTimelineTargetCol = FIRST_TIMELINE_COL
    Else
        GetTimelineTargetCol = FIRST_TIMELINE_COL + slotOffset
    End If

End Function

' Fournit le bord gauche de la tâche à partir de sa date de début et de l'origine temporelle du projet.
Public Function TimelineLeft( _
    ByVal ws As Worksheet, _
    ByVal projectStart As Variant, _
    ByVal taskStart As Variant) As Double

    TimelineLeft = TimelineDateStartX(ws, projectStart, taskStart)

End Function

' Mesure la largeur comprise entre début et fin inclusifs, sans rendre de largeur négative lorsque les bornes ne sont pas exploitables.
Public Function TimelineWidth( _
    ByVal ws As Worksheet, _
    ByVal projectStart As Variant, _
    ByVal taskStart As Variant, _
    ByVal taskFinish As Variant) As Double

    Dim leftPos As Double
    Dim rightPos As Double

    If Not HasValue(projectStart) Then Exit Function
    If Not HasValue(taskStart) Then Exit Function
    If Not HasValue(taskFinish) Then Exit Function

    leftPos = TimelineLeft(ws, projectStart, taskStart)
    rightPos = TimelineRightAfterFinish(ws, projectStart, taskFinish)

    If rightPos <= leftPos Then
        TimelineWidth = 0
    Else
        TimelineWidth = rightPos - leftPos
    End If

End Function

' Recherche une date dans les en-têtes en vue jour ; dans la branche regroupée actuelle, rend la première colonne temporelle plutôt qu'une recherche dans les libellés.
Private Function TimelineColumnFromDate( _
    ByVal ws As Worksheet, _
    ByVal anyDate As Variant) As Long

    Dim lastCol As Long
    Dim c As Long
    Dim targetDate As Date
    Dim headerVal As Variant

    If Not HasValue(anyDate) Then Exit Function

    targetDate = CDate(anyDate)

    lastCol = ws.cells(HEADER_ROW_2, ws.Columns.Count).End(xlToLeft).Column
    If lastCol < FIRST_TIMELINE_COL Then Exit Function

    For c = FIRST_TIMELINE_COL To lastCol

        headerVal = ws.cells(HEADER_ROW_2, c).value

        If IsAggregatedScaleMode() Then
            TimelineColumnFromDate = FIRST_TIMELINE_COL + GetTimelineSlotIndex(GetScalePeriodStart(CDate(anyDate)), CDate(anyDate))
            Exit Function
        Else
            If IsDate(headerVal) Then
                If CLng(CDate(headerVal)) = CLng(targetDate) Then
                    TimelineColumnFromDate = c
                    Exit Function
                End If
            End If
        End If

    Next c

End Function

' Déduit directement la colonne depuis le début du projet et l'échelle, sans parcourir ni vérifier les valeurs des en-têtes physiques.
Public Function TimelineColumnFromHeaderDate_Exact( _
    ByVal ws As Worksheet, _
    ByVal projectStart As Variant, _
    ByVal taskDate As Variant) As Long

    Dim perfScope As clsPerfScope
    Dim targetCol As Long

    Set perfScope = Profiler_BeginScope("TimelineColumnFromHeaderDate_Exact", "Timeline Direct Lookup")

    If ws Is Nothing Then Exit Function
    If Not HasValue(projectStart) Then Exit Function
    If Not HasValue(taskDate) Then Exit Function

    targetCol = GetTimelineTargetCol(projectStart, taskDate)
    If targetCol < FIRST_TIMELINE_COL Then Exit Function

    TimelineColumnFromHeaderDate_Exact = targetCol

End Function
