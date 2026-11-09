VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Feuil16"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True

' Nom et mission : Feuil16 est le module attaché à la feuille FINANCE, surface de travail financier du projet.
' Responsabilité : module sans procédure ni événement propre ; ne possède pas les règles financières présentées dans la feuille.
' Entrées : aucune entrée de procédure ; les saisies et projections de FINANCE restent des données de feuille.
' Sorties : aucune sortie VBA locale à ce composant.
' Interactions : les services Finance préparent et traitent la feuille ; les changements de cellules passent par la gestion commune des événements.
' Limites : ne calcule ni budget ni prévision de coût et n'assure pas la persistance des enregistrements Finance.

