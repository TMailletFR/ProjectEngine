VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsDashboardReadContext"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Nom et mission : clsDashboardReadContext rassemble les sources déjà préparées pour une lecture Dashboard.
' Responsabilité : conserver ensemble les références WBS et CALC, leurs correspondances de colonnes et la projection S-Curve d'un même contexte.
' Entrées : objets préparés par mod_DashboardReadContext lors de la création du contexte.
' Sorties : propriétés donnant accès aux mêmes tables, dictionnaires et projection, sans nouvelle recherche dans le classeur.
' Interactions : le service de contexte initialise l'objet ; les lecteurs Dashboard réutilisent ses références pour accéder aux sources cohérentes fournies.
' Limites : aucun calcul ni orchestration ; les propriétés sont sans setter public mais renvoient les objets d'origine, pas des copies immuables.


'===============================================================================
' DOMAINE / DOMAIN : Dashboard
'
' FR
' Encapsule l'etat et le contrat Dashboard Read Context sans exposer ses structures mutables.
' Ne porte aucune orchestration de workflow.
'
' EN
' Encapsulates Dashboard Read Context state and contract without exposing mutable internals.
' Owns no workflow orchestration.
'
' CONTRATS / CONTRACTS : WbsTable, CalcTable, WbsColumns, CalcColumns, SCurveProjection
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


Private mWbsTable As ListObject
Private mCalcTable As ListObject
Private mWbsColumns As Object
Private mCalcColumns As Object
Private mSCurveProjection As Object

' Réunit les tables, cartes de colonnes et projection S-Curve reçues dans un contexte partagé de lecture, sans les copier ni les recalculer.
Friend Sub InitializeDashboardReadContext( _
    ByVal wbsTable As ListObject, _
    ByVal calcTable As ListObject, _
    ByVal wbsColumns As Object, _
    ByVal calcColumns As Object, _
    ByVal scurveProjection As Object)

    Set mWbsTable = wbsTable
    Set mCalcTable = calcTable
    Set mWbsColumns = wbsColumns
    Set mCalcColumns = calcColumns
    Set mSCurveProjection = scurveProjection

End Sub

' Fournit la table WBS déjà résolue pour ce contexte de lecture Dashboard.
Public Property Get WbsTable() As ListObject
    Set WbsTable = mWbsTable
End Property

' Fournit la table CALC du contexte sans refaire sa recherche dans les feuilles.
Public Property Get CalcTable() As ListObject
    Set CalcTable = mCalcTable
End Property

' Expose la correspondance de colonnes WBS préparée lors de l'initialisation, par référence au même objet.
Public Property Get WbsColumns() As Object
    Set WbsColumns = mWbsColumns
End Property

' Expose la correspondance de colonnes CALC pour les lecteurs qui partagent ce contexte.
Public Property Get CalcColumns() As Object
    Set CalcColumns = mCalcColumns
End Property

' Fournit la projection S-Curve déjà associée au contexte au lieu de demander une nouvelle préparation.
Public Property Get SCurveProjection() As Object
    Set SCurveProjection = mSCurveProjection
End Property
