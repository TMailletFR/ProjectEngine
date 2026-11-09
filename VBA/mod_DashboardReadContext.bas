Attribute VB_Name = "mod_DashboardReadContext"
Option Explicit

' Nom et mission : mod_DashboardReadContext réunit les sources de lecture utilisées par les vues Dashboard.
' Responsabilité : charge les références WBS et CALC, leurs correspondances de colonnes et la projection S-Curve dans un contexte commun.
' Entrées : tables WBS et CALC du classeur et données de S-Curve fournies par son service.
' Sorties : instance clsDashboardReadContext initialisée avec ces références et projections.
' Interactions : CanonicalIdentity fournit les correspondances de colonnes ; SCurve_BuildDashboardProjection prépare la contribution S-Curve ; mod_Dashboard consomme le contexte.
' Limites : ne recalcule pas le planning et ne rend pas le Dashboard ; les tables sont transmises par référence, sans constituer une copie figée de toutes leurs données.


'===============================================================================
' DOMAINE / DOMAIN : Dashboard
'
' FR
' Charge le contexte de lecture WBS, CALC et S-Curve commun aux trois modes Dashboard.
' Ne doit pas contourner les contrats publics des autres domaines.
'
' EN
' Loads the WBS, CALC and S-Curve read context shared by the three Dashboard modes.
' Must not bypass public contracts owned by other domains.
'
' CONTRATS / CONTRACTS : DashboardReadContext_Load
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


Private Const DASHBOARD_WBS_SHEET As String = "WBS"
Private Const DASHBOARD_WBS_TABLE As String = "tbl_WBS"
Private Const DASHBOARD_CALC_SHEET As String = "CALC"
Private Const DASHBOARD_CALC_TABLE As String = "tbl_CALC"

' Résout les tables WBS et CALC, demande leurs index de colonnes et la projection S-Curve, puis les réunit dans un nouveau contexte de lecture Dashboard.
Public Function DashboardReadContext_Load() As clsDashboardReadContext

    Dim context As clsDashboardReadContext
    Dim tblWBS As ListObject
    Dim tblCalc As ListObject
    Dim mapWBS As Object
    Dim mapCalc As Object
    Dim scurveProjection As Object

    Set tblWBS = ThisWorkbook.Worksheets(DASHBOARD_WBS_SHEET).ListObjects(DASHBOARD_WBS_TABLE)
    Set tblCalc = ThisWorkbook.Worksheets(DASHBOARD_CALC_SHEET).ListObjects(DASHBOARD_CALC_TABLE)
    Set mapWBS = CanonicalIdentity_BuildColumnMap(tblWBS)
    Set mapCalc = CanonicalIdentity_BuildColumnMap(tblCalc)
    Set scurveProjection = SCurve_BuildDashboardProjection()

    Set context = New clsDashboardReadContext
    context.InitializeDashboardReadContext tblWBS, tblCalc, mapWBS, mapCalc, scurveProjection
    Set DashboardReadContext_Load = context

End Function
