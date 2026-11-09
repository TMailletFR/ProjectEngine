Attribute VB_Name = "mod_Variances"
Option Explicit

' Nom et mission : mod_Variances établit les écarts de début, de fin et de durée entre le planning calculé et une référence de base par tâche.
' Responsabilité : retrouver les références des feuilles, compléter celles déductibles des prédécesseurs, les agréger aux parents et publier les trois écarts WBS.
' Entrées : hiérarchie WBS, dates et durées de référence, prédécesseurs saisis, calendrier et dates calculées.
' Sorties : colonnes d'écart de début, de fin et de durée ; une référence impossible à établir laisse l'écart correspondant vide.
' Interactions : l'analyseur commun interprète les liens ; les fonctions de calendrier calculent les durées et décalages ; WBSWriteGuard encadre l'écriture des trois colonnes.
' Limites : ne réécrit pas toute la WBS et ne modifie pas les codes WBS lus. Les écarts de dates sont des différences calendaires ; les durées sont évaluées selon le calendrier de tâche.


' Construit les références des tâches et synthèses puis prépare et publie les trois colonnes d'écarts WBS. Signale les erreurs de préparation à la console et les propage.
Public Sub Compute_And_Push_Variances(Optional ByVal consoleMessages As Collection)

    Dim perfScope As clsPerfScope

    Dim wsWBS As Worksheet
    Dim tblWBS As ListObject
    Dim mapWBS As Object

    Dim rowById As Object
    Dim rowByWbs As Object
    Dim parentRows As Object
    Dim directChildrenRows As Object
    Dim leafRows As Object

    Dim refStartByRow As Object
    Dim refFinishByRow As Object
    Dim refDurByRow As Object

    Dim outSV() As Variant
    Dim outFV() As Variant
    Dim outDV() As Variant

    Dim requiredCols As Variant
    Dim failureNumber As Long
    Dim failureDescription As String

    Set perfScope = Profiler_BeginScope("Compute_And_Push_Variances", "Variances")

    On Error GoTo ErrHandler

    Set wsWBS = ThisWorkbook.Worksheets("WBS")
    Set tblWBS = wsWBS.ListObjects("tbl_WBS")

    If tblWBS.DataBodyRange Is Nothing Then Exit Sub

    Set mapWBS = CanonicalIdentity_BuildColumnMap(tblWBS)

    requiredCols = Array( _
        VTS_COL_ID, _
        VTS_COL_WBS, _
        VTS_COL_PREDECESSORS_WBS, _
        VTS_COL_BASELINE_START, _
        VTS_COL_BASELINE_DURATION, _
        VTS_COL_BASELINE_FINISH, _
        VTS_COL_CALCULATED_START, _
        VTS_COL_CALCULATED_FINISH, _
        VTS_COL_CALCULATED_DURATION, _
        VTS_COL_DRIVING_LOGIC, _
        VTS_COL_START_VARIANCE, _
        VTS_COL_FINISH_VARIANCE, _
        VTS_COL_DURATION_VARIANCE _
    )

    Core_RequireColumns mapWBS, requiredCols, "Compute_And_Push_Variances / tbl_WBS"

    Set rowById = CreateObject("Scripting.Dictionary")
    Set rowByWbs = CreateObject("Scripting.Dictionary")
    Set parentRows = CreateObject("Scripting.Dictionary")
    Set directChildrenRows = CreateObject("Scripting.Dictionary")
    Set leafRows = CreateObject("Scripting.Dictionary")

    Variance_BuildWbsIndexes _
        tblWBS, mapWBS, rowById, rowByWbs, parentRows, directChildrenRows, leafRows

    Set refStartByRow = CreateObject("Scripting.Dictionary")
    Set refFinishByRow = CreateObject("Scripting.Dictionary")
    Set refDurByRow = CreateObject("Scripting.Dictionary")

    Variance_BuildLeafBaselineReferences _
        tblWBS, mapWBS, rowByWbs, leafRows, _
        refStartByRow, refFinishByRow, refDurByRow

    Variance_RollupParentBaselineReferences _
        tblWBS, mapWBS, directChildrenRows, parentRows, _
        refStartByRow, refFinishByRow, refDurByRow

    Variance_BuildOutputArrays _
        tblWBS, mapWBS, _
        refStartByRow, refFinishByRow, refDurByRow, _
        outSV, outFV, outDV

    Variance_WriteOutputArraysToWBS tblWBS, outSV, outFV, outDV

    Exit Sub

ErrHandler:
    failureNumber = Err.Number
    failureDescription = Err.Description
    CalcBridge_AddOrShowConsoleMessage consoleMessages, "STOP", "DIAG.VARIANCES.ERROR", _
        TextCatalog_Arguments("Details", failureDescription)
    Err.Raise failureNumber, "Compute_And_Push_Variances", failureDescription

End Sub

' Indexe les lignes par identifiant et code WBS, puis distingue parents, enfants directs et feuilles à partir de la hiérarchie présente.
Private Sub Variance_BuildWbsIndexes( _
    ByVal tblWBS As ListObject, _
    ByVal mapWBS As Object, _
    ByVal rowById As Object, _
    ByVal rowByWbs As Object, _
    ByVal parentRows As Object, _
    ByVal directChildrenRows As Object, _
    ByVal leafRows As Object)

    Dim r As Long
    Dim idVal As String
    Dim wbsVal As String
    Dim parentWbs As String
    Dim parentRow As Long

    For r = 1 To tblWBS.ListRows.Count

        idVal = Trim$(CStr(tblWBS.DataBodyRange.Cells(r, mapWBS(VTS_COL_ID)).value))
        wbsVal = NormalizeWBSCode(CStr(tblWBS.DataBodyRange.Cells(r, mapWBS(VTS_COL_WBS)).value))

        If idVal <> "" Then rowById(idVal) = r
        If wbsVal <> "" Then rowByWbs(wbsVal) = r

        If Not directChildrenRows.Exists(CStr(r)) Then
            Set directChildrenRows(CStr(r)) = New Collection
        End If

    Next r

    For r = 1 To tblWBS.ListRows.Count

        wbsVal = NormalizeWBSCode(CStr(tblWBS.DataBodyRange.Cells(r, mapWBS(VTS_COL_WBS)).value))

        If wbsVal <> "" Then

            parentWbs = GetParentWBSCode(wbsVal)

            If parentWbs <> "" Then
                If rowByWbs.Exists(parentWbs) Then

                    parentRow = CLng(rowByWbs(parentWbs))

                    If Not directChildrenRows.Exists(CStr(parentRow)) Then
                        Set directChildrenRows(CStr(parentRow)) = New Collection
                    End If

                    directChildrenRows(CStr(parentRow)).Add r
                    parentRows(CStr(parentRow)) = True

                End If
            End If
        End If

    Next r

    For r = 1 To tblWBS.ListRows.Count
        If Not parentRows.Exists(CStr(r)) Then
            leafRows(CStr(r)) = True
        End If
    Next r

End Sub

' Retient les dates de référence saisies des feuilles ou reconstruit une référence lorsque durée et prédécesseurs feuilles résolus le permettent. Respecte les types de liens, décalages et calendriers sans forcer une référence manquante.
Private Sub Variance_BuildLeafBaselineReferences( _
    ByVal tblWBS As ListObject, _
    ByVal mapWBS As Object, _
    ByVal rowByWbs As Object, _
    ByVal leafRows As Object, _
    ByVal refStartByRow As Object, _
    ByVal refFinishByRow As Object, _
    ByVal refDurByRow As Object)

    Dim remaining As Object
    Dim progressed As Boolean
    Dim passCount As Long
    Dim maxPass As Long

    Dim key As Variant
    Dim r As Long

    Dim bs As Variant
    Dim bf As Variant
    Dim bd As Variant

    Dim predText As String
    Dim predTokens As Collection
    Dim token As Variant

    Dim predWbs As String
    Dim linkType As String
    Dim lagVal As Double
    Dim parsedLag As Long
    Dim rawToken As String
    Dim parseError As String
    Dim predRow As Long

    Dim hasValidPred As Boolean
    Dim hasUnresolvedPred As Boolean
    Dim bestStart As Variant
    Dim candidateStart As Variant
    Dim data As Variant, calendarType As String

    Set remaining = CreateObject("Scripting.Dictionary")
    data = tblWBS.DataBodyRange.Value2

    For Each key In leafRows.Keys
        remaining(CStr(key)) = True
    Next key

    maxPass = tblWBS.ListRows.Count + 5
    passCount = 0

    Do
        progressed = False
        passCount = passCount + 1

        For Each key In remaining.Keys

            r = CLng(key)

            bs = GetCellValue(data(r, mapWBS(VTS_COL_BASELINE_START)))
            bf = GetCellValue(data(r, mapWBS(VTS_COL_BASELINE_FINISH)))
            bd = GetCellValue(data(r, mapWBS(VTS_COL_BASELINE_DURATION)))
            calendarType = NormalizeCalendarType(data(r, mapWBS(VTS_COL_CAL)))

            If HasValue(bs) And HasValue(bf) Then

                refStartByRow(CStr(r)) = bs
                refFinishByRow(CStr(r)) = bf

                If HasValue(bd) And IsNumeric(bd) Then
                    refDurByRow(CStr(r)) = CLng(CDbl(bd))
                Else
                    refDurByRow(CStr(r)) = DateDiffWorkingDays(bs, bf, calendarType)
                End If

                remaining.Remove CStr(r)
                progressed = True
                GoTo NextRemainingTask

            End If

            If Not HasValue(bd) Then GoTo NextRemainingTask
            If Not IsNumeric(bd) Then GoTo NextRemainingTask
            If CDbl(bd) <= 0 Then GoTo NextRemainingTask

            predText = Trim$(CStr(data(r, mapWBS(VTS_COL_PREDECESSORS_WBS))))

            If predText = "" Then GoTo NextRemainingTask

            Set predTokens = ParsePredecessorWbsTokens(predText)

            hasValidPred = False
            hasUnresolvedPred = False
            bestStart = Empty

            For Each token In predTokens

                If Not mod_Utils.ParsePredecessorToken(CStr(token), predWbs, linkType, parsedLag, rawToken, parseError) Then
                    Err.Raise vbObjectError + 8615, "Compute_And_Push_Variances", parseError
                End If
                lagVal = CDbl(parsedLag)

                predWbs = NormalizeWBSCode(predWbs)

                If predWbs <> "" Then
                    If rowByWbs.Exists(predWbs) Then

                        predRow = CLng(rowByWbs(predWbs))

                        If leafRows.Exists(CStr(predRow)) Then

                            hasValidPred = True

                            If refStartByRow.Exists(CStr(predRow)) And refFinishByRow.Exists(CStr(predRow)) Then

                                Select Case UCase$(linkType)

                                    Case "SS"
                                        candidateStart = ApplyLag(refStartByRow(CStr(predRow)), lagVal, calendarType, "SS")

                                    Case "FF"
                                        candidateStart = SubtractWorkingDays(ApplyLag(refFinishByRow(CStr(predRow)), lagVal, calendarType, "FF"), bd, calendarType)

                                    Case Else
                                        candidateStart = ApplyLag(refFinishByRow(CStr(predRow)), lagVal, calendarType, "FS")

                                End Select

                                If Not HasValue(bestStart) Then
                                    bestStart = candidateStart
                                ElseIf CDbl(candidateStart) > CDbl(bestStart) Then
                                    bestStart = candidateStart
                                End If

                            Else
                                hasUnresolvedPred = True
                            End If

                        End If
                    End If
                End If

            Next token

            If hasValidPred And Not hasUnresolvedPred And HasValue(bestStart) Then

                refStartByRow(CStr(r)) = bestStart
                refFinishByRow(CStr(r)) = AddWorkingDays(bestStart, bd, calendarType)
                refDurByRow(CStr(r)) = CLng(CDbl(bd))

                remaining.Remove CStr(r)
                progressed = True

            End If

NextRemainingTask:
        Next key

    Loop While remaining.Count > 0 And progressed And passCount <= maxPass

End Sub

' Remonte aux parents le début le plus tôt et la fin la plus tardive des enfants disposant d'une référence, puis calcule leur durée selon le calendrier.
Private Sub Variance_RollupParentBaselineReferences( _
    ByVal tblWBS As ListObject, _
    ByVal mapWBS As Object, _
    ByVal directChildrenRows As Object, _
    ByVal parentRows As Object, _
    ByVal refStartByRow As Object, _
    ByVal refFinishByRow As Object, _
    ByVal refDurByRow As Object)

    Dim changed As Boolean
    Dim passCount As Long
    Dim maxPass As Long
    Dim parentKey As Variant
    Dim childRow As Variant

    Dim minStart As Variant
    Dim maxFinish As Variant
    Dim hasChildRef As Boolean
    Dim data As Variant

    data = tblWBS.DataBodyRange.Value2
    maxPass = parentRows.Count + 5
    passCount = 0

    Do
        changed = False
        passCount = passCount + 1

        For Each parentKey In parentRows.Keys

            minStart = Empty
            maxFinish = Empty
            hasChildRef = False

            If directChildrenRows.Exists(CStr(parentKey)) Then

                For Each childRow In directChildrenRows(CStr(parentKey))

                    If refStartByRow.Exists(CStr(childRow)) And refFinishByRow.Exists(CStr(childRow)) Then

                        If Not hasChildRef Then
                            minStart = refStartByRow(CStr(childRow))
                            maxFinish = refFinishByRow(CStr(childRow))
                            hasChildRef = True
                        Else
                            If CDbl(refStartByRow(CStr(childRow))) < CDbl(minStart) Then
                                minStart = refStartByRow(CStr(childRow))
                            End If

                            If CDbl(refFinishByRow(CStr(childRow))) > CDbl(maxFinish) Then
                                maxFinish = refFinishByRow(CStr(childRow))
                            End If
                        End If

                    End If

                Next childRow

            End If

            If hasChildRef Then

                If Not refStartByRow.Exists(CStr(parentKey)) Then
                    refStartByRow(CStr(parentKey)) = minStart
                    refFinishByRow(CStr(parentKey)) = maxFinish
                    refDurByRow(CStr(parentKey)) = DateDiffWorkingDays(minStart, maxFinish, data(CLng(parentKey), mapWBS(VTS_COL_CAL)))
                    changed = True

                ElseIf CDbl(refStartByRow(CStr(parentKey))) <> CDbl(minStart) _
                    Or CDbl(refFinishByRow(CStr(parentKey))) <> CDbl(maxFinish) Then

                    refStartByRow(CStr(parentKey)) = minStart
                    refFinishByRow(CStr(parentKey)) = maxFinish
                    refDurByRow(CStr(parentKey)) = DateDiffWorkingDays(minStart, maxFinish, data(CLng(parentKey), mapWBS(VTS_COL_CAL)))
                    changed = True

                End If

            End If

        Next parentKey

    Loop While changed And passCount <= maxPass

End Sub

' Prépare les écarts entre dates calculées et références disponibles : différences de dates pour début et fin, différence de durées de travail pour la durée.
Private Sub Variance_BuildOutputArrays( _
    ByVal tblWBS As ListObject, _
    ByVal mapWBS As Object, _
    ByVal refStartByRow As Object, _
    ByVal refFinishByRow As Object, _
    ByVal refDurByRow As Object, _
    ByRef outSV() As Variant, _
    ByRef outFV() As Variant, _
    ByRef outDV() As Variant)

    Dim r As Long
    Dim cs As Variant
    Dim cf As Variant
    Dim cd As Variant
    Dim data As Variant

    data = tblWBS.DataBodyRange.Value2
    ReDim outSV(1 To tblWBS.ListRows.Count, 1 To 1)
    ReDim outFV(1 To tblWBS.ListRows.Count, 1 To 1)
    ReDim outDV(1 To tblWBS.ListRows.Count, 1 To 1)

    For r = 1 To tblWBS.ListRows.Count

        cs = GetCellValue(data(r, mapWBS(VTS_COL_CALCULATED_START)))
        cf = GetCellValue(data(r, mapWBS(VTS_COL_CALCULATED_FINISH)))
        cd = DateDiffWorkingDays(cs, cf, data(r, mapWBS(VTS_COL_CAL)))

        If HasValue(cs) And refStartByRow.Exists(CStr(r)) Then
            outSV(r, 1) = CLng(CDbl(cs) - CDbl(refStartByRow(CStr(r))))
        Else
            outSV(r, 1) = vbNullString
        End If

        If HasValue(cf) And refFinishByRow.Exists(CStr(r)) Then
            outFV(r, 1) = CLng(CDbl(cf) - CDbl(refFinishByRow(CStr(r))))
        Else
            outFV(r, 1) = vbNullString
        End If

        If HasValue(cd) And refDurByRow.Exists(CStr(r)) Then
            outDV(r, 1) = CLng(CDbl(cd) - CDbl(refDurByRow(CStr(r))))
        Else
            outDV(r, 1) = vbNullString
        End If

    Next r

End Sub

' Écrit uniquement les trois colonnes d'écarts au format entier dans une autorisation WBS ciblée, puis referme cette autorisation, y compris après une erreur d'écriture.
Private Sub Variance_WriteOutputArraysToWBS( _
    ByVal tblWBS As ListObject, _
    ByRef outSV() As Variant, _
    ByRef outFV() As Variant, _
    ByRef outDV() As Variant)

    Dim allowedFields As Variant
    Dim writeScopeToken As Long

    On Error GoTo ErrHandler

    allowedFields = Array( _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_START_VARIANCE), _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_FINISH_VARIANCE), _
        SchemaCurrentColumnTitle(VTS_TABLE_WBS, VTS_COL_DURATION_VARIANCE) _
    )

    writeScopeToken = OpenAuthorizedWBSWriteScope( _
        "Variance_WriteOutputArraysToWBS", allowedFields)

    SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_START_VARIANCE).DataBodyRange.NumberFormat = "0"
    SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_FINISH_VARIANCE).DataBodyRange.NumberFormat = "0"
    SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_DURATION_VARIANCE).DataBodyRange.NumberFormat = "0"

    SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_START_VARIANCE).DataBodyRange.value = outSV
    SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_FINISH_VARIANCE).DataBodyRange.value = outFV
    SchemaListColumn(tblWBS, VTS_TABLE_WBS, VTS_COL_DURATION_VARIANCE).DataBodyRange.value = outDV

SafeExit:
    On Error Resume Next
    CloseAuthorizedWBSWriteScope writeScopeToken
    On Error GoTo 0
    Exit Sub

ErrHandler:
    Resume SafeExit

End Sub

' Uniformise en mémoire les séparateurs d'un code WBS et retire ses espaces de bord sans modifier la cellule source.
Private Function NormalizeWBSCode(ByVal value As String) As String

    value = Trim$(CStr(value))
    value = Replace(value, ",", ".")
    NormalizeWBSCode = value

End Function

' Retrouve le niveau WBS immédiatement supérieur pour relier les lignes à leurs parents.
Private Function GetParentWBSCode(ByVal wbsCode As String) As String

    Dim p As Long

    wbsCode = NormalizeWBSCode(wbsCode)
    p = InStrRev(wbsCode, ".")

    If p > 0 Then
        GetParentWBSCode = Left$(wbsCode, p - 1)
    Else
        GetParentWBSCode = vbNullString
    End If

End Function

' Sépare les prédécesseurs saisis par points-virgules et conserve les éléments non vides pour leur interprétation par l'analyseur commun.
Private Function ParsePredecessorWbsTokens(ByVal predText As String) As Collection

    Dim result As Collection
    Dim parts() As String
    Dim i As Long
    Dim token As String

    Set result = New Collection

    predText = Trim$(CStr(predText))

    If predText <> "" Then
        parts = Split(predText, ";")

        For i = LBound(parts) To UBound(parts)
            token = Trim$(parts(i))
            If token <> "" Then result.Add token
        Next i
    End If

    Set ParsePredecessorWbsTokens = result

End Function

'------------------------------------------------------------------------------
' FR: Analyse Predecessor Token et extrait les informations utiles.
' EN: Parses Predecessor Token and extracts useful information.
'------------------------------------------------------------------------------
