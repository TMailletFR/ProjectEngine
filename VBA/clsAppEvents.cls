VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsAppEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Nom et mission : clsAppEvents reçoit les changements de cellules émis au niveau de l'application Excel.
' Responsabilité : filtrer ces événements pour ne transmettre que ceux du classeur porteur au gestionnaire commun.
' Entrées : objet Application raccordé à App, feuille modifiée et plage concernée de l'événement SheetChange.
' Sorties : appel de Handle_Worksheet_Change pour les changements appartenant à ThisWorkbook.
' Interactions : l'initialisation des événements raccorde l'application ; le gestionnaire commun de feuilles applique les règles du produit.
' Limites : ne porte aucune règle métier ni rendu et ignore les autres classeurs ainsi que les événements sans feuille ou sans plage.


'===============================================================================
' DOMAINE / DOMAIN : Workbook / Sheet Events
'
' FR
' Encapsule l'etat et le contrat App Events sans exposer ses structures mutables.
' Ne porte aucune orchestration de workflow.
'
' EN
' Encapsulates App Events state and contract without exposing mutable internals.
' Owns no workflow orchestration.
'
' CONTRATS / CONTRACTS : Aucun / None
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : App_SheetChange
'===============================================================================

    
    Public WithEvents App As Application
Attribute App.VB_VarHelpID = -1

' Transmet le changement au gestionnaire commun seulement si feuille et plage sont présentes et si la feuille appartient exactement au classeur porteur.
    Private Sub App_SheetChange(ByVal Sh As Object, ByVal target As Range)
        If Sh Is Nothing Then Exit Sub
        If target Is Nothing Then Exit Sub
        If Not (Sh.parent Is ThisWorkbook) Then Exit Sub

        Handle_Worksheet_Change Sh, target
    
    End Sub

    
    


