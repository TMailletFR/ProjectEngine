VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Feuil15"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True

' Nom et mission : Feuil15 est le module attaché à __PE_SVG_CACHE, feuille de conservation des tracés SVG du Gantt.
' Responsabilité : aucune procédure et aucun événement propre ; la gestion du cache appartient au service de dépendances SVG.
' Entrées : aucune entrée de procédure ; les métadonnées et segments persistés sont des données de feuille.
' Sorties : aucun calcul ni contrôle exécuté par ce module vide.
' Interactions : mod_GanttDependencySvg écrit, relit et invalide le cache de la feuille très masquée.
' Limites : ne valide pas la compatibilité du cache et ne publie pas l'image ; ces opérations sont réalisées par le service, pas par la feuille ou son module.

