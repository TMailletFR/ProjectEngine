Attribute VB_Name = "mod_OwnerDataAccessHarness"
Option Explicit

' Nom et mission : mod_OwnerDataAccessHarness teste les contrats de lecture et de mutation des services propriétaires de données.
' Responsabilité : prépare des données artificielles et vérifie CalcState, le stockage de simulation et la projection SCurve destinée au Dashboard.
' Entrées : copie temporaire de test possédant les tables techniques attendues.
' Sorties : résultat PASS ou FAIL accompagné du premier contrat non respecté.
' Interactions : appelle les contrats publics de CalcState, GanttSimulation, GanttLive et SCurve, puis compare les valeurs effectivement retournées.
' Limites : harnais explicite hors workflow produit, réservé aux copies car il remplace des lignes techniques ; ne prouve ni le rendu visible ni tous les critères de complétude de la projection.


' Remplace les données techniques d'une copie de test par des cas artificiels puis vérifie signatures, état sale, résultats simulés et plages ou avancements SCurve ; ne teste pas la complétude globale ni le rendu visible.
Public Function OwnerDataAccessHarness_Smoke() As String

    Dim wsState As Worksheet
    Dim tblState As ListObject
    Dim stateRow As ListRow
    Dim signatures As Object
    Dim wsSimulation As Worksheet
    Dim tblSimulation As ListObject
    Dim simulationRow As ListRow
    Dim resultById As Object
    Dim legacyResultById As Object
    Dim scenarioById As Object
    Dim resultValues As Variant
    Dim scenarioValues As Variant
    Dim wsSCurve As Worksheet
    Dim tblSCurve As ListObject
    Dim wsCalcSCurve As Worksheet
    Dim tblCalcSCurve As ListObject
    Dim scurveProjection As Object

    On Error GoTo Fail

    Ensure_CalcState_Table
    Set wsState = ThisWorkbook.Worksheets("CALC_STATE")
    Set tblState = wsState.ListObjects("tbl_CALC_STATE")
    OwnerDataAccessHarness_ClearRows tblState
    Set stateRow = tblState.ListRows.Add
    stateRow.Range.Cells(1, tblState.ListColumns("ID").Index).value = "OWNER-DATA-STATE-1"
    stateRow.Range.Cells(1, tblState.ListColumns("Row Signature").Index).value = "SIG-OWNER-1"
    stateRow.Range.Cells(1, tblState.ListColumns("Run Status").Index).value = "OK"

    Set signatures = CalcState_GetSignatureByIdMap()
    OwnerDataAccessHarness_Assert signatures.Count = 1, "CalcState signature count"
    OwnerDataAccessHarness_Assert signatures.Exists("OWNER-DATA-STATE-1"), "CalcState signature ID"
    OwnerDataAccessHarness_Assert CStr(signatures("OWNER-DATA-STATE-1")) = "SIG-OWNER-1", "CalcState signature value"
    OwnerDataAccessHarness_Assert CalcState_GetRunStatus() = "OK", "CalcState run status"
    CalcState_MarkDirty
    OwnerDataAccessHarness_Assert CStr(tblState.ListColumns("Run Status").DataBodyRange.Cells(1, 1).value) = "DIRTY", "CalcState dirty mutation"

    Set wsSimulation = Ensure_CalcGanttTest_Sheet()
    Set tblSimulation = Ensure_CalcGanttTest_Table(wsSimulation)
    ResizeTableToRowCount_Generic tblSimulation, 0
    Set simulationRow = tblSimulation.ListRows.Add
    OwnerDataAccessHarness_SetValue tblSimulation, 1, "ID", "OWNER-DATA-SIM-1"
    OwnerDataAccessHarness_SetValue tblSimulation, 1, "Task Type", "LEVEL_OF_EFFORT"
    OwnerDataAccessHarness_SetValue tblSimulation, 1, "Is Summary", "No"
    OwnerDataAccessHarness_SetValue tblSimulation, 1, "Calc Test Start", 46000
    OwnerDataAccessHarness_SetValue tblSimulation, 1, "Calc Test Finish", 46004
    OwnerDataAccessHarness_SetValue tblSimulation, 1, "Calc Test Duration", 5
    OwnerDataAccessHarness_SetValue tblSimulation, 1, "Calc Test Progress", 0.4
    OwnerDataAccessHarness_SetValue tblSimulation, 1, "Input Progress", 0.35
    OwnerDataAccessHarness_SetValue tblSimulation, 1, "Error Flag", ""
    OwnerDataAccessHarness_SetValue tblSimulation, 1, "Any Test Value", "Yes"

    Set resultById = GanttSimulation_BuildResultByIdMap()
    OwnerDataAccessHarness_Assert resultById.Exists("OWNER-DATA-SIM-1"), "Simulation result ID"
    resultValues = resultById("OWNER-DATA-SIM-1")
    OwnerDataAccessHarness_Assert CLng(resultValues(2)) = 5, "Simulation result duration"
    OwnerDataAccessHarness_Assert CStr(resultValues(6)) = "Yes", "Simulation Any Test Value"

    Set legacyResultById = GanttLive_BuildTestByIdMap()
    OwnerDataAccessHarness_Assert legacyResultById.Count = resultById.Count, "GanttLive facade count"
    resultValues = legacyResultById("OWNER-DATA-SIM-1")
    OwnerDataAccessHarness_Assert CLng(resultValues(2)) = 5, "GanttLive facade payload"

    Set scenarioById = GanttSimulation_BuildScenarioBaselineById()
    OwnerDataAccessHarness_Assert scenarioById.Exists("OWNER-DATA-SIM-1"), "Scenario baseline ID"
    scenarioValues = scenarioById("OWNER-DATA-SIM-1")
    OwnerDataAccessHarness_Assert CLng(scenarioValues(1)) = 5, "Scenario baseline duration"
    OwnerDataAccessHarness_Assert CBool(scenarioValues(4)), "Scenario baseline LOE alias"

    OwnerDataAccessHarness_Assert Not GanttSimulation_HasErrors(), "Simulation error state false"
    OwnerDataAccessHarness_SetValue tblSimulation, 1, "Error Flag", "ERROR"
    OwnerDataAccessHarness_Assert GanttSimulation_HasErrors(), "Simulation error state true"

    Set wsSCurve = ThisWorkbook.Worksheets("SCURVE")
    Set tblSCurve = wsSCurve.ListObjects("tbl_SCURVE")
    ResizeTableToRowCount_Generic tblSCurve, 3
    OwnerDataAccessHarness_SetValue tblSCurve, 1, "Date", CLng(Date) - 1
    OwnerDataAccessHarness_SetValue tblSCurve, 2, "Date", CLng(Date)
    OwnerDataAccessHarness_SetValue tblSCurve, 3, "Date", CLng(Date) + 1
    OwnerDataAccessHarness_SetValue tblSCurve, 1, "Cumulative Baseline", 0.1
    OwnerDataAccessHarness_SetValue tblSCurve, 2, "Cumulative Baseline", 0.4
    OwnerDataAccessHarness_SetValue tblSCurve, 3, "Cumulative Baseline", 0.8
    OwnerDataAccessHarness_SetValue tblSCurve, 1, "Cumulative Actual", 0.05
    OwnerDataAccessHarness_SetValue tblSCurve, 2, "Cumulative Actual", 0.25
    OwnerDataAccessHarness_SetValue tblSCurve, 3, "Cumulative Actual", 0.25
    OwnerDataAccessHarness_SetValue tblSCurve, 1, "Calculated Curve Dashed", 0.05
    OwnerDataAccessHarness_SetValue tblSCurve, 2, "Calculated Curve Dashed", 0.25
    OwnerDataAccessHarness_SetValue tblSCurve, 3, "Calculated Curve Dashed", 0.75

    Set wsCalcSCurve = ThisWorkbook.Worksheets("CALC_SCURVE")
    Set tblCalcSCurve = wsCalcSCurve.ListObjects("tbl_CALC_SCURVE")
    ResizeTableToRowCount_Generic tblCalcSCurve, 2
    OwnerDataAccessHarness_SetValue tblCalcSCurve, 1, "SCurve Actualized Weight", 0.2
    OwnerDataAccessHarness_SetValue tblCalcSCurve, 2, "SCurve Actualized Weight", 0.3

    Set scurveProjection = SCurve_BuildDashboardProjection()
    OwnerDataAccessHarness_Assert scurveProjection.Exists("DateRange"), "S-Curve date range"
    OwnerDataAccessHarness_Assert scurveProjection.Exists("BaselineRange"), "S-Curve baseline range"
    OwnerDataAccessHarness_Assert scurveProjection.Exists("ActualRange"), "S-Curve actual range"
    OwnerDataAccessHarness_Assert scurveProjection.Exists("ForecastRange"), "S-Curve forecast range"
    OwnerDataAccessHarness_Assert scurveProjection("DateRange").Rows.Count = 3, "S-Curve projection row count"
    OwnerDataAccessHarness_Assert Abs(CDbl(scurveProjection("PlannedProgress")) - 0.4) < 0.0000001, "S-Curve planned progress"
    OwnerDataAccessHarness_Assert Abs(CDbl(scurveProjection("ActualProgress")) - 0.5) < 0.0000001, "S-Curve actual progress"

    OwnerDataAccessHarness_Smoke = "PASS"
    Exit Function

Fail:
    OwnerDataAccessHarness_Smoke = "FAIL: " & Err.Number & " - " & Err.Description

End Function

' Supprime les lignes d'une table de données artificielles du harnais avant de préparer le cas suivant ; ne doit pas viser une table utilisateur en usage normal.
Private Sub OwnerDataAccessHarness_ClearRows(ByVal tbl As ListObject)

    Do While tbl.ListRows.Count > 0
        tbl.ListRows(tbl.ListRows.Count).Delete
    Loop

End Sub

' Écrit la valeur artificielle d'un test dans une ligne et une colonne nommées de la table fournie.
Private Sub OwnerDataAccessHarness_SetValue( _
    ByVal tbl As ListObject, _
    ByVal rowIndex As Long, _
    ByVal columnName As String, _
    ByVal value As Variant)

    tbl.ListColumns(columnName).DataBodyRange.Cells(rowIndex, 1).value = value

End Sub

' Arrête le test avec le nom du contrat dont l'observation ne correspond pas à la valeur attendue.
Private Sub OwnerDataAccessHarness_Assert(ByVal condition As Boolean, ByVal contractName As String)

    If Not condition Then Err.Raise vbObjectError + 3260, "OwnerDataAccessHarness", contractName

End Sub
