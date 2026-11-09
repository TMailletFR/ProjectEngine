VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Feuil18"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True

' Nom et mission : Feuil18 est le module attaché à FINANCE_DATA, support des données persistées du domaine financier.
' Responsabilité : aucun code ni événement propre ; les règles de lecture et d'écriture appartiennent aux services Finance et à leur stockage.
' Entrées : aucune entrée de procédure ; les enregistrements FINANCE_DATA sont des données de feuille distinctes du module VBA.
' Sorties : aucune écriture ou restitution effectuée directement par ce composant vide.
' Interactions : mod_FinanceStore assure l'accès au stockage financier utilisé par les services Finance.
' Limites : ne valide pas les montants, ne recalcule pas les synthèses et ne décide pas des transactions de stockage.

