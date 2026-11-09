Attribute VB_Name = "mod_AppEventsService"
Option Explicit

' Nom et mission : mod_AppEventsService expose l'accès partagé à l'initialisation des événements Application du classeur.
' Responsabilité : délègue cette initialisation sans créer ni conserver sa propre instance d'écoute des événements.
' Entrées : demande d'un workflow qui a besoin des événements Application.
' Sorties : appel à l'initialisation portée par ThisWorkbook.
' Interactions : ThisWorkbook.Init_AppEvents crée si nécessaire clsAppEvents et la raccorde à l'Application Excel.
' Limites : ThisWorkbook reste propriétaire de l'instance ; ce module ne possède ni traitement métier d'événement ni logique de rendu.


' Demande à ThisWorkbook de créer si nécessaire son écouteur d'événements et de le raccorder à l'Application Excel, sans introduire de second propriétaire.
Public Sub AppEvents_EnsureInitialized()

    ThisWorkbook.Init_AppEvents

End Sub
