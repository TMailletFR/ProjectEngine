Attribute VB_Name = "mod_CalendarEngine"
Option Explicit

' Nom et mission : mod_CalendarEngine applique les calendriers hebdomadaires communs aux calculs de dates du planning.
' Responsabilité : normalise les calendriers 5/7, 6/7 et 7/7, compte les jours travaillés et applique durées et décalages de dépendance.
' Entrées : dates ou numéros de série, durées et décalages convertis en jours entiers, calendrier et type de lien FS, SS ou FF.
' Sorties : dates numériques, durées inclusives, écarts signés et motifs de week-end pour les fonctions Excel.
' Interactions : les moteurs de calcul et d'analytics réutilisent ces règles ; Utils détermine la présence des valeurs et le catalogue fournit les erreurs.
' Limites : ne connaît ni jours fériés ni exceptions datées ; une durée inclusive n'est pas un décalage et une date absente produit généralement Empty.


'===============================================================================
' DOMAINE / DOMAIN : Calendar
'
' FR
' Applique les calendriers 5D/6D aux decalages, durees et recherches de jours ouvrables.
' Ne doit pas contourner les contrats publics des autres domaines.
'
' EN
' Applies 5D/6D calendars to offsets, durations and working-day searches.
' Must not bypass public contracts owned by other domains.
'
' CONTRATS / CONTRACTS : NormalizeCalendarType, IsValidCalendarType, IsWorkingDay, NextWorkingDay, PreviousWorkingDay, AddWorkingDays, SubtractWorkingDays, DateDiffWorkingDays
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


Public Const CALENDAR_7D As String = "7j/7"
Public Const CALENDAR_6D As String = "6j/7"
Public Const CALENDAR_5D As String = "5j/7"

' Reconnaît les écritures françaises et anglaises des calendriers 5, 6 ou 7 jours par semaine. Une saisie vide signifie 7/7 ; une valeur inconnue provoque une erreur.
Public Function NormalizeCalendarType(ByVal rawValue As Variant) As String

    Dim txt As String

    txt = LCase$(Trim$(CStr(rawValue)))
    txt = Replace(txt, " ", vbNullString)

    Select Case txt
        Case vbNullString, "7j/7", "7/7", "7j", "7d/7", "7d"
            NormalizeCalendarType = CALENDAR_7D

        Case "6j/7", "6/7", "6j", "6d/7", "6d"
            NormalizeCalendarType = CALENDAR_6D

        Case "5j/7", "5/7", "5j", "5d/7", "5d"
            NormalizeCalendarType = CALENDAR_5D

        Case Else
    Err.Raise vbObjectError + 7601, "NormalizeCalendarType", _
        PlanningMessageText_Format("DIAG.TECH.INVALID_CALENDAR_TYPE", _
            TextCatalog_Arguments("Value", CStr(rawValue)), TextCatalog_Arguments("Value", CStr(rawValue)))
    End Select

End Function

' Vérifie qu'un calendrier peut être normalisé sans laisser remonter son erreur à l'appelant.
Public Function IsValidCalendarType(ByVal rawValue As Variant) As Boolean

    On Error GoTo InvalidValue
    NormalizeCalendarType rawValue
    IsValidCalendarType = True
    Exit Function

InvalidValue:
    IsValidCalendarType = False

End Function

' Excel formula adapter: aliases and validation remain owned by NormalizeCalendarType.

' Traduit le calendrier en masque lundi-dimanche utilisable par les fonctions de jours ouvrés Excel.
Public Function Calendar_ExcelWeekendPattern(ByVal calendarType As Variant) As String
    Select Case NormalizeCalendarType(calendarType)
        Case CALENDAR_5D: Calendar_ExcelWeekendPattern = "0000011"
        Case CALENDAR_6D: Calendar_ExcelWeekendPattern = "0000001"
        Case CALENDAR_7D: Calendar_ExcelWeekendPattern = "0000000"
    End Select
End Function

' Indique si la date est travaillée selon la semaine de 5, 6 ou 7 jours, sans intégrer de calendrier de jours fériés.
Public Function IsWorkingDay( _
    ByVal dateValue As Variant, _
    Optional ByVal calendarType As Variant = "") As Boolean

    Dim calType As String
    Dim weekdayIndex As Long

    If Not HasValue(dateValue) Then Exit Function

    calType = NormalizeCalendarType(calendarType)
    weekdayIndex = Weekday(CDate(dateValue), vbMonday)

    Select Case calType
        Case CALENDAR_7D
            IsWorkingDay = True

        Case CALENDAR_6D
            IsWorkingDay = (weekdayIndex <= 6)

        Case CALENDAR_5D
            IsWorkingDay = (weekdayIndex <= 5)
    End Select

End Function

' Trouve le premier jour travaillé strictement après la date fournie, ou renvoie Empty si elle manque.
Public Function NextWorkingDay( _
    ByVal dateValue As Variant, _
    Optional ByVal calendarType As Variant = "") As Variant

    Dim d As Date
    Dim calType As String

    If Not HasValue(dateValue) Then
        NextWorkingDay = Empty
        Exit Function
    End If

    calType = NormalizeCalendarType(calendarType)
    d = VBA.DateValue(CDate(dateValue)) + 1

    Do While Not IsWorkingDay(d, calType)
        d = d + 1
    Loop

    NextWorkingDay = CDbl(d)

End Function

' Trouve le premier jour travaillé strictement avant la date fournie.
Public Function PreviousWorkingDay( _
    ByVal dateValue As Variant, _
    Optional ByVal calendarType As Variant = "") As Variant

    Dim d As Date
    Dim calType As String

    If Not HasValue(dateValue) Then
        PreviousWorkingDay = Empty
        Exit Function
    End If

    calType = NormalizeCalendarType(calendarType)
    d = VBA.DateValue(CDate(dateValue)) - 1

    Do While Not IsWorkingDay(d, calType)
        d = d - 1
    Loop

    PreviousWorkingDay = CDbl(d)

End Function

' Calcule la fin d'une durée positive en comptant le premier jour travaillé comme jour 1 ; normalise le début vers l'avant si nécessaire.
Public Function AddWorkingDays( _
    ByVal startDate As Variant, _
    ByVal durationDays As Variant, _
    Optional ByVal calendarType As Variant = "") As Variant

    Dim calType As String
    Dim remaining As Long
    Dim d As Date
    Dim perfScope As clsPerfScope

    Set perfScope = Profiler_BeginScope("AddWorkingDays", "Calendar")

    If Not HasValue(startDate) Then
        AddWorkingDays = Empty
        Exit Function
    End If

    If Not HasValue(durationDays) Then
        AddWorkingDays = Empty
        Exit Function
    End If

    If Not IsNumeric(durationDays) Then
        AddWorkingDays = Empty
        Exit Function
    End If

    remaining = Calendar_WholeDays(durationDays)
    If remaining <= 0 Then
        AddWorkingDays = Empty
        Exit Function
    End If

    calType = NormalizeCalendarType(calendarType)
    d = NormalizeToWorkingDayForward(startDate, calType)
    remaining = remaining - 1

    Do While remaining > 0
        d = CDate(NextWorkingDay(d, calType))
        remaining = remaining - 1
    Loop

    AddWorkingDays = CDbl(d)

End Function

' Retrouve le début d'une durée positive inclusive depuis une fin normalisée vers le jour travaillé précédent si nécessaire.
Public Function SubtractWorkingDays( _
    ByVal finishDate As Variant, _
    ByVal durationDays As Variant, _
    Optional ByVal calendarType As Variant = "") As Variant

    Dim calType As String
    Dim remaining As Long
    Dim d As Date
    Dim perfScope As clsPerfScope

    Set perfScope = Profiler_BeginScope("SubtractWorkingDays", "Calendar")

    If Not HasValue(finishDate) Then
        SubtractWorkingDays = Empty
        Exit Function
    End If

    If Not HasValue(durationDays) Then
        SubtractWorkingDays = Empty
        Exit Function
    End If

    If Not IsNumeric(durationDays) Then
        SubtractWorkingDays = Empty
        Exit Function
    End If

    remaining = Calendar_WholeDays(durationDays)
    If remaining <= 0 Then
        SubtractWorkingDays = Empty
        Exit Function
    End If

    calType = NormalizeCalendarType(calendarType)
    d = NormalizeToWorkingDayBackward(finishDate, calType)
    remaining = remaining - 1

    Do While remaining > 0
        d = CDate(PreviousWorkingDay(d, calType))
        remaining = remaining - 1
    Loop

    SubtractWorkingDays = CDbl(d)

End Function

' Compte les jours travaillés entre deux dates, bornes incluses. Renvoie Empty si une borne manque ou si la fin précède le début.
Public Function DateDiffWorkingDays( _
    ByVal startDate As Variant, _
    ByVal finishDate As Variant, _
    Optional ByVal calendarType As Variant = "") As Variant

    Dim calType As String
    Dim startSerial As Long
    Dim finishSerial As Long
    Dim perfScope As clsPerfScope

    Set perfScope = Profiler_BeginScope("DateDiffWorkingDays", "Calendar")

    If Not HasValue(startDate) Then
        DateDiffWorkingDays = Empty
        Exit Function
    End If

    If Not HasValue(finishDate) Then
        DateDiffWorkingDays = Empty
        Exit Function
    End If

    calType = NormalizeCalendarType(calendarType)
    startSerial = CLng(VBA.DateValue(CDate(startDate)))
    finishSerial = CLng(VBA.DateValue(CDate(finishDate)))

    If finishSerial < startSerial Then
        DateDiffWorkingDays = Empty
        Exit Function
    End If

    Select Case calType
        Case CALENDAR_7D
            DateDiffWorkingDays = finishSerial - startSerial + 1
        Case CALENDAR_6D
            DateDiffWorkingDays = CountWorkingDaysFast(startSerial, finishSerial, 6)
        Case CALENDAR_5D
            DateDiffWorkingDays = CountWorkingDaysFast(startSerial, finishSerial, 5)
        Case Else
        Err.Raise vbObjectError + 7603, "DateDiffWorkingDays", _
            PlanningMessageText_Format("DIAG.TECH.UNSUPPORTED_CALENDAR_TYPE", _
                TextCatalog_Arguments("Value", calType), TextCatalog_Arguments("Value", calType))
    End Select

End Function

' Applique le décalage d'un lien au calendrier du destinataire : FS part du jour travaillé suivant, SS et FF de la date normalisée vers l'avant. Refuse les autres types.
Public Function ApplyLag( _
    ByVal baseDate As Variant, _
    ByVal lagDays As Variant, _
    Optional ByVal calendarType As Variant = "", _
    Optional ByVal linkType As String = "FS") As Variant

    Dim calType As String
    Dim lagVal As Long
    Dim anchorDate As Variant
    Dim perfScope As clsPerfScope

    Set perfScope = Profiler_BeginScope("ApplyLag", "Calendar")

    If Not HasValue(baseDate) Then
        ApplyLag = Empty
        Exit Function
    End If

    If Not HasValue(lagDays) Then
        lagVal = 0
    ElseIf IsNumeric(lagDays) Then
        lagVal = Calendar_WholeDays(lagDays)
    Else
        ApplyLag = Empty
        Exit Function
    End If

    calType = NormalizeCalendarType(calendarType)

    Select Case UCase$(Trim$(linkType))
        Case "FS", ""
            anchorDate = NextWorkingDay(baseDate, calType)
        Case "SS", "FF"
            anchorDate = NormalizeToWorkingDayForward(baseDate, calType)
        Case Else
            Err.Raise vbObjectError + 7602, "ApplyLag", _
                TextCatalog_Format("CORE.ERROR.UNSUPPORTED_CALENDAR_LAG_TYPE", TEXT_LANGUAGE_EN, _
                    TextCatalog_Arguments("LinkType", linkType))
    End Select

    ApplyLag = ShiftWorkingDays(anchorDate, lagVal, calType)

End Function

' Décale une date du nombre de jours travaillés demandé, avec zéro pour un décalage absent.
Public Function OffsetWorkingDays( _
    ByVal dateValue As Variant, _
    ByVal offsetDays As Variant, _
    Optional ByVal calendarType As Variant = "") As Variant

    Dim offsetVal As Long
    Dim calType As String

    If Not HasValue(dateValue) Then
        OffsetWorkingDays = Empty
        Exit Function
    End If

    If HasValue(offsetDays) Then
        offsetVal = Calendar_WholeDays(offsetDays)
    Else
        offsetVal = 0
    End If

    calType = NormalizeCalendarType(calendarType)
    OffsetWorkingDays = ShiftWorkingDays(dateValue, offsetVal, calType)

End Function

' Mesure l'écart signé en jours travaillés sans compter le jour de départ ; impose au moins une unité en valeur absolue lorsque les dates distinctes donneraient zéro.
Public Function SignedWorkingDayDelta( _
    ByVal startDate As Variant, _
    ByVal finishDate As Variant, _
    Optional ByVal calendarType As Variant = "") As Variant

    Dim diffVal As Variant
    Dim calType As String

    If Not HasValue(startDate) Then
        SignedWorkingDayDelta = Empty
        Exit Function
    End If

    If Not HasValue(finishDate) Then
        SignedWorkingDayDelta = Empty
        Exit Function
    End If

    calType = NormalizeCalendarType(calendarType)

    If VBA.DateValue(CDate(finishDate)) >= VBA.DateValue(CDate(startDate)) Then
        diffVal = DateDiffWorkingDays(startDate, finishDate, calType)
        If HasValue(diffVal) Then
            SignedWorkingDayDelta = CLng(diffVal) - 1
            If VBA.DateValue(CDate(finishDate)) > VBA.DateValue(CDate(startDate)) Then
                If CLng(SignedWorkingDayDelta) = 0 Then SignedWorkingDayDelta = 1
            End If
        End If
    Else
        diffVal = DateDiffWorkingDays(finishDate, startDate, calType)
        If HasValue(diffVal) Then
            SignedWorkingDayDelta = -(CLng(diffVal) - 1)
            If CLng(SignedWorkingDayDelta) = 0 Then SignedWorkingDayDelta = -1
        End If
    End If

End Function


' Expose la mesure signée commune pour comparer une date exigée à la date effectivement retenue.
Public Function SignedWorkingDayOffset( _
    ByVal requiredDate As Variant, _
    ByVal actualDate As Variant, _
    Optional ByVal calendarType As Variant = "") As Variant

    SignedWorkingDayOffset = SignedWorkingDayDelta(requiredDate, actualDate, calendarType)

End Function

' Normalise la date dans le sens du déplacement puis avance ou recule du nombre de jours travaillés demandé.
Private Function ShiftWorkingDays( _
    ByVal dateValue As Variant, _
    ByVal offsetDays As Long, _
    ByVal calendarType As String) As Variant

    Dim d As Date
    Dim i As Long

    If Not HasValue(dateValue) Then
        ShiftWorkingDays = Empty
        Exit Function
    End If

    If offsetDays >= 0 Then
        d = NormalizeToWorkingDayForward(dateValue, calendarType)
        For i = 1 To offsetDays
            d = CDate(NextWorkingDay(d, calendarType))
        Next i
    Else
        d = NormalizeToWorkingDayBackward(dateValue, calendarType)
        For i = 1 To Abs(offsetDays)
            d = CDate(PreviousWorkingDay(d, calendarType))
        Next i
    End If

    ShiftWorkingDays = CDbl(d)

End Function

' Ramène une date non travaillée au prochain jour autorisé, en conservant une date déjà travaillée.
Private Function NormalizeToWorkingDayForward( _
    ByVal dateValue As Variant, _
    ByVal calendarType As String) As Date

    Dim d As Date

    d = VBA.DateValue(CDate(dateValue))
    Do While Not IsWorkingDay(d, calendarType)
        d = d + 1
    Loop

    NormalizeToWorkingDayForward = d

End Function

' Ramène une date non travaillée au jour autorisé précédent, sans déplacer une date déjà travaillée.
Private Function NormalizeToWorkingDayBackward( _
    ByVal dateValue As Variant, _
    ByVal calendarType As String) As Date

    Dim d As Date

    d = VBA.DateValue(CDate(dateValue))
    Do While Not IsWorkingDay(d, calendarType)
        d = d - 1
    Loop

    NormalizeToWorkingDayBackward = d

End Function

' Refuse les fractions plutôt que laisser CLng arrondir silencieusement une durée ou un décalage ; aucun support horaire n'est ajouté.
Private Function Calendar_WholeDays(ByVal value As Variant) As Long
    If CDbl(value) <> Fix(CDbl(value)) Then
        Err.Raise vbObjectError + 7604, "Calendar_WholeDays", _
            PlanningMessageText_Format("DIAG.CALENDAR.WHOLE_DAYS", TextCatalog_Arguments("Value", CStr(value)))
    End If
    Calendar_WholeDays = CLng(value)
End Function

' Compte les semaines complètes en une opération puis examine au plus six jours restants pour éviter un parcours quotidien des longues périodes.
Private Function CountWorkingDaysFast( _
    ByVal startSerial As Long, _
    ByVal finishSerial As Long, _
    ByVal workDaysPerWeek As Long) As Long

    Dim totalDays As Long
    Dim fullWeeks As Long
    Dim remainderDays As Long
    Dim i As Long
    Dim d As Date

    totalDays = finishSerial - startSerial + 1
    fullWeeks = totalDays \ 7
    remainderDays = totalDays Mod 7

    CountWorkingDaysFast = fullWeeks * workDaysPerWeek

    For i = 0 To remainderDays - 1
        d = CDate(startSerial + i)
        If Weekday(d, vbMonday) <= workDaysPerWeek Then
            CountWorkingDaysFast = CountWorkingDaysFast + 1
        End If
    Next i

End Function
