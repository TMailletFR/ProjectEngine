Attribute VB_Name = "mod_GanttGeometry"
Option Explicit

' Nom et mission : mod_GanttGeometry fournit les mesures verticales communes des éléments dessinés sur les lignes du Gantt.
' Responsabilité : définir les marges et dimensions des barres, jalons et synthèses, ainsi que le mode de rattachement Excel des formes et lignes.
' Entrées : feuille Gantt, numéro de ligne, largeur de cellule et forme à rattacher.
' Sorties : positions et dimensions en points ; propriété Placement fixée à xlMoveAndSize pour les formes reçues.
' Interactions : les composants de dessin utilisent ces mesures pour partager les mêmes marges et tailles minimales.
' Limites : ne crée aucune forme et ne décide pas du rafraîchissement ; les mesures lisent les dimensions de la feuille et les procédures de placement modifient une propriété Excel.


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
' CONTRATS / CONTRACTS : GetGanttRowTop, GetGanttRowHeight, GetGanttRowMid, GetGanttBarTop, GetGanttBarHeight, GetGanttCompactTaskMarkerSize, GetGanttMilestoneSize, GetGanttSummaryTop
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


' Pure vertical geometry and render placement helpers extracted from mod_Gantt.
' Keep offsets and placement semantics identical to the legacy renderer.
'=====================================================

Private Const FIRST_TIMELINE_COL As Long = 11

' Lit la position verticale du début d'une ligne à l'origine de la zone temporelle du Gantt.
Public Function GetGanttRowTop(ByVal ws As Worksheet, ByVal ganttRow As Long) As Double

    GetGanttRowTop = ws.cells(ganttRow, FIRST_TIMELINE_COL).Top

End Function

' Lit la hauteur réelle de la ligne pour adapter les éléments dessinés aux dimensions de la feuille.
Public Function GetGanttRowHeight(ByVal ws As Worksheet, ByVal ganttRow As Long) As Double

    GetGanttRowHeight = ws.rows(ganttRow).Height

End Function

' Calcule le milieu vertical de la ligne, point d'alignement commun pour les formes centrées et leurs raccordements.
Public Function GetGanttRowMid(ByVal ws As Worksheet, ByVal ganttRow As Long) As Double

    GetGanttRowMid = GetGanttRowTop(ws, ganttRow) + (GetGanttRowHeight(ws, ganttRow) / 2)

End Function

' Place le haut d'une barre quatre points sous le début de sa ligne.
Public Function GetGanttBarTop(ByVal ws As Worksheet, ByVal ganttRow As Long) As Double

    GetGanttBarTop = GetGanttRowTop(ws, ganttRow) + 4

End Function

' Réserve quatre points de marge en haut et en bas de la barre, avec une hauteur minimale de deux points.
Public Function GetGanttBarHeight(ByVal ws As Worksheet, ByVal ganttRow As Long) As Double

    GetGanttBarHeight = GetGanttRowHeight(ws, ganttRow) - 8
    If GetGanttBarHeight < 2 Then GetGanttBarHeight = 2

End Function

' Limite le repère compact à la hauteur de barre et à la largeur de cellule disponible moins six points, avec un minimum de deux points.
Public Function GetGanttCompactTaskMarkerSize( _
    ByVal ws As Worksheet, _
    ByVal ganttRow As Long, _
    ByVal cellWidth As Double) As Double

    GetGanttCompactTaskMarkerSize = WorksheetFunction.Min(GetGanttBarHeight(ws, ganttRow), cellWidth - 6)
    If GetGanttCompactTaskMarkerSize < 2 Then GetGanttCompactTaskMarkerSize = 2

End Function

' Dimensionne le jalon à partir de la hauteur de ligne diminuée de six points, sans descendre sous deux points.
Public Function GetGanttMilestoneSize(ByVal ws As Worksheet, ByVal ganttRow As Long) As Double

    GetGanttMilestoneSize = GetGanttRowHeight(ws, ganttRow) - 6
    If GetGanttMilestoneSize < 2 Then GetGanttMilestoneSize = 2

End Function

' Fixe le bord supérieur de la synthèse quatre points sous le début de ligne, comme pour une barre.
Public Function GetGanttSummaryTop(ByVal ws As Worksheet, ByVal ganttRow As Long) As Double

    GetGanttSummaryTop = GetGanttRowTop(ws, ganttRow) + 4

End Function

' Fixe le bord inférieur de la synthèse quatre points au-dessus de la fin de ligne.
Public Function GetGanttSummaryBottom(ByVal ws As Worksheet, ByVal ganttRow As Long) As Double

    GetGanttSummaryBottom = GetGanttRowTop(ws, ganttRow) + GetGanttRowHeight(ws, ganttRow) - 4

End Function

' Rattache la forme aux cellules avec xlMoveAndSize : Excel peut la déplacer et la redimensionner quand les cellules changent.
Public Sub ApplyGanttRenderShapePlacement(ByVal shp As Shape)

    On Error Resume Next

    'Les formes suivent les déplacements et redimensionnements des cellules.
    'Le rendu recale ensuite leur géométrie lors de l'actualisation appropriée ;
    'une actualisation locale ne recrée pas systématiquement toutes les formes.
    shp.Placement = xlMoveAndSize

    On Error GoTo 0

End Sub

' Applique également xlMoveAndSize à une ligne dessinée pour qu'elle suive les déplacements et redimensionnements des cellules.
Public Sub ApplyGanttRenderLinePlacement(ByVal shp As Shape)

    On Error Resume Next

    'Comme les barres, les lignes suivent les cellules avec xlMoveAndSize.
    'Leur géométrie finale relève du rendu ; ce réglage ne les rend pas flottantes.
    shp.Placement = xlMoveAndSize

    On Error GoTo 0

End Sub
