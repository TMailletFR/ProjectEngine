VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsParsedPlanningNetwork"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Nom et mission : clsParsedPlanningNetwork expose une collection ordonnée de liens de planning déjà interprétés.
' Responsabilité : conserve la collection des liens et la disponibilité des colonnes de leur source pour les lecteurs du réseau canonique.
' Entrées : collection de clsParsedPlanningLink et dictionnaire de colonnes fournis lors de l'initialisation interne.
' Sorties : nombre de liens, accès à un lien par index et test de présence d'une colonne.
' Interactions : est initialisé par le chargeur ParsedPlanningNetwork et consulté par les consommateurs du réseau, dont le calcul et le Gantt.
' Limites : ne calcule ni dates, ni ordre des tâches, ni routes graphiques ; copie la collection mais conserve les références des liens et du dictionnaire de colonnes, sans copie profonde.


'===============================================================================
' DOMAINE / DOMAIN : Parsed Planning Network
'
' FR
' Proprietaire canonique du reseau de planning parse et de ses liens immuables.
' Ne calcule ni ordre topologique, ni politique Core, ni routing Gantt.
'
' EN
' Canonical owner of the parsed planning network and its immutable links.
' Does not calculate topological order, Core policy or Gantt routing.
'
' CONTRATS / CONTRACTS : Count, Item, HasColumn
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


Private mLinks As Collection
Private mColumns As Object

' Copie les références des liens dans une collection propre au réseau et conserve le dictionnaire des colonnes fourni ; n'effectue pas une copie profonde des objets.
Friend Sub InitializeNetworkFrom(ByVal links As Collection, ByVal columns As Object)

    Dim link As clsParsedPlanningLink

    Set mLinks = New Collection
    For Each link In links
        mLinks.Add link
    Next link

    Set mColumns = columns

End Sub

' Fournit le nombre de liens du réseau chargé pour permettre leur parcours sans exposer la collection elle-même.
Public Property Get Count() As Long
    Count = mLinks.Count
End Property

' Retourne la référence du lien à l'index demandé ; cette propriété est aussi l'accès par défaut de l'objet réseau.
Public Property Get Item(ByVal index As Long) As clsParsedPlanningLink
Attribute Item.VB_UserMemId = 0
    Set Item = mLinks(index)
End Property

' Indique si la source chargée possédait la colonne demandée avant qu'un consommateur utilise ses informations.
Public Function HasColumn(ByVal columnName As String) As Boolean
    HasColumn = mColumns.Exists(columnName)
End Function
