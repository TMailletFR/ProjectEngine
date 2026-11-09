VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsCompiledExecutionNetwork"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Nom et mission : clsCompiledExecutionNetwork transporte la structure de dépendances préparée pour une exécution du planning et des analyses.
' Responsabilité : conserver les index de tâches, relations hiérarchiques, liens, ordre de calcul et composantes de réseau fournis par le compilateur.
' Entrées : dictionnaires, collections et tableaux préparés par mod_CompiledExecutionNetwork pour le jeu de données courant.
' Sorties : accès aux relations par identifiant ou indice entier, compteurs du réseau et indicateur de couverture topologique.
' Interactions : le calcul des tâches et les analyses partagent ces structures pour éviter de reconstruire chacun les mêmes relations.
' Limites : ne lit ni n'écrit Excel et ne calcule pas les dates ; les références de dictionnaires et collections sont prêtées en lecture seule par convention, sans immutabilité imposée par VBA.


'===============================================================================
' DOMAINE / DOMAIN : Core Calculation / Analytics
'
' FR
' Snapshot transactionnel immuable de la structure d'execution d'un dataset.
' Partage les index, adjacences et ordres entre Core et analytics.
' Ne possede ni Excel, ni writers, ni cache inter-transaction.
'
' EN
' Immutable transaction snapshot of a dataset execution structure.
' Shares indexes, adjacency and orders between Core and analytics.
' Owns neither Excel, writers nor an inter-transaction cache.
'
' CONTRATS / CONTRACTS : InitializeStructures, InitializeIndexedArrays, structural property getters
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================

Private mRowById As Object
Private mParentIds As Object
Private mDirectChildrenById As Object
Private mChildrenByPred As Object
Private mValidLeafIds As Object
Private mLoeIds As Object
Private mTopoOrder As Collection
Private mAnalyticsPredsById As Object
Private mAnalyticsChildrenById As Object
Private mPredLagBySuccPred As Object
Private mPredTypeBySuccPred As Object
Private mIdToWbs As Object
Private mNodeIndexById As Object

Private mNodeIds As Variant
Private mRowsByNode As Variant
Private mParentByNode As Variant
Private mPredOffsets As Variant
Private mPredNodes As Variant
Private mPredTypes As Variant
Private mPredLags As Variant
Private mCorePredOffsets As Variant
Private mCorePredNodes As Variant
Private mCorePredIds As Variant
Private mCorePredTypes As Variant
Private mCorePredLags As Variant
Private mCorePredSummarySourceIds As Variant
Private mTopoNodes As Variant
Private mComponentByNode As Variant

Private mNodeCount As Long
Private mLeafCount As Long
Private mEdgeCount As Long
Private mComponentCount As Long
Private mIsValid As Boolean

' Attache au réseau les index et relations construits par le compilateur afin qu'ils soient partagés entre calcul planning et analyses, sans les reconstruire.
Friend Sub InitializeStructures( _
    ByVal rowById As Object, _
    ByVal parentIds As Object, _
    ByVal directChildrenById As Object, _
    ByVal childrenByPred As Object, _
    ByVal validLeafIds As Object, _
    ByVal loeIds As Object, _
    ByVal topoOrder As Collection, _
    ByVal analyticsPredsById As Object, _
    ByVal analyticsChildrenById As Object, _
    ByVal predLagBySuccPred As Object, _
    ByVal predTypeBySuccPred As Object, _
    ByVal idToWbs As Object, _
    ByVal nodeIndexById As Object)

    Set mRowById = rowById
    Set mParentIds = parentIds
    Set mDirectChildrenById = directChildrenById
    Set mChildrenByPred = childrenByPred
    Set mValidLeafIds = validLeafIds
    Set mLoeIds = loeIds
    Set mTopoOrder = topoOrder
    Set mAnalyticsPredsById = analyticsPredsById
    Set mAnalyticsChildrenById = analyticsChildrenById
    Set mPredLagBySuccPred = predLagBySuccPred
    Set mPredTypeBySuccPred = predTypeBySuccPred
    Set mIdToWbs = idToWbs
    Set mNodeIndexById = nodeIndexById

End Sub

' Conserve la représentation complète des prédécesseurs destinée au calcul des tâches, avec les identifiants nécessaires aux diagnostics et l'origine des liens issus d'un parent.
Friend Sub InitializeCoreIndexedArrays( _
    ByRef predOffsets As Variant, _
    ByRef predNodes As Variant, _
    ByRef predIds As Variant, _
    ByRef predTypes As Variant, _
    ByRef predLags As Variant, _
    ByRef predSummarySourceIds As Variant)

    mCorePredOffsets = predOffsets
    mCorePredNodes = predNodes
    mCorePredIds = predIds
    mCorePredTypes = predTypes
    mCorePredLags = predLags
    mCorePredSummarySourceIds = predSummarySourceIds

End Sub

' Conserve les tableaux indexés du réseau, son ordre de calcul et ses composantes, puis mémorise les compteurs et la validité fournis par le compilateur.
Friend Sub InitializeIndexedArrays( _
    ByRef nodeIds As Variant, _
    ByRef rowsByNode As Variant, _
    ByRef parentByNode As Variant, _
    ByRef predOffsets As Variant, _
    ByRef predNodes As Variant, _
    ByRef predTypes As Variant, _
    ByRef predLags As Variant, _
    ByRef topoNodes As Variant, _
    ByRef componentByNode As Variant, _
    ByVal edgeCount As Long, _
    ByVal componentCount As Long, _
    ByVal isValid As Boolean)

    mNodeIds = nodeIds
    mRowsByNode = rowsByNode
    mParentByNode = parentByNode
    mPredOffsets = predOffsets
    mPredNodes = predNodes
    mPredTypes = predTypes
    mPredLags = predLags
    mTopoNodes = topoNodes
    mComponentByNode = componentByNode

    mNodeCount = mRowById.Count
    mLeafCount = mValidLeafIds.Count
    mEdgeCount = edgeCount
    mComponentCount = componentCount
    mIsValid = isValid

End Sub

' Prête l'index reliant un identifiant de tâche à sa ligne de données ; le consommateur doit le copier avant toute modification.
Public Property Get RowById() As Object
    Set RowById = mRowById
End Property

' Prête l'ensemble des identifiants de tâches parentes pour distinguer les synthèses des feuilles du planning.
Public Property Get ParentIds() As Object
    Set ParentIds = mParentIds
End Property

' Prête les listes d'enfants directs par tâche parente afin de parcourir la hiérarchie déjà compilée.
Public Property Get DirectChildrenById() As Object
    Set DirectChildrenById = mDirectChildrenById
End Property

' Prête les successeurs associés à chaque prédécesseur pour les parcours du moteur de calcul.
Public Property Get ChildrenByPred() As Object
    Set ChildrenByPred = mChildrenByPred
End Property

' Prête l'ensemble des tâches feuilles participant au réseau standard, hors tâches d'effort continu.
Public Property Get ValidLeafIds() As Object
    Set ValidLeafIds = mValidLeafIds
End Property

' Prête l'ensemble des tâches d'effort continu afin de les traiter séparément du réseau standard.
Public Property Get LoeIds() As Object
    Set LoeIds = mLoeIds
End Property

' Prête l'ordre de traitement des feuilles préparé selon leurs dépendances, sans refaire le tri du réseau.
Public Property Get TopoOrder() As Collection
    Set TopoOrder = mTopoOrder
End Property

' Prête les prédécesseurs retenus pour les analyses afin qu'elles utilisent les relations compilées communes.
Public Property Get AnalyticsPredsById() As Object
    Set AnalyticsPredsById = mAnalyticsPredsById
End Property

' Prête les successeurs retenus pour les analyses et leurs parcours du réseau.
Public Property Get AnalyticsChildrenById() As Object
    Set AnalyticsChildrenById = mAnalyticsChildrenById
End Property

' Prête les décalages des liens repérés par couple successeur-prédécesseur pour les calculs analytiques.
Public Property Get PredLagBySuccPred() As Object
    Set PredLagBySuccPred = mPredLagBySuccPred
End Property

' Prête les types de liens associés aux couples de tâches pour appliquer les relations de début et de fin appropriées.
Public Property Get PredTypeBySuccPred() As Object
    Set PredTypeBySuccPred = mPredTypeBySuccPred
End Property

' Prête la correspondance entre identifiant de tâche et code WBS, notamment pour restituer des diagnostics lisibles.
Public Property Get IdToWbs() As Object
    Set IdToWbs = mIdToWbs
End Property

' Prête la correspondance entre identifiant métier et indice entier utilisé dans les tableaux du réseau.
Public Property Get NodeIndexById() As Object
    Set NodeIndexById = mNodeIndexById
End Property

' Restitue les identifiants rangés par indice de nœud pour relier les calculs sur tableaux aux tâches métier.
Public Property Get NodeIds() As Variant
    NodeIds = mNodeIds
End Property

' Restitue la ligne de données associée à chaque nœud afin de retrouver ses entrées et sorties dans le tableau de calcul.
Public Property Get RowsByNode() As Variant
    RowsByNode = mRowsByNode
End Property

' Restitue l'indice du parent de chaque nœud pour les parcours hiérarchiques sans recherche par texte.
Public Property Get ParentByNode() As Variant
    ParentByNode = mParentByNode
End Property

' Restitue les bornes des prédécesseurs de chaque nœud dans les tableaux de liens utilisés par les analyses.
Public Property Get PredOffsets() As Variant
    PredOffsets = mPredOffsets
End Property

' Restitue la suite des indices de prédécesseurs à parcourir entre les bornes de chaque nœud.
Public Property Get PredNodes() As Variant
    PredNodes = mPredNodes
End Property

' Restitue les types de dépendance dans le même ordre que les prédécesseurs indexés.
Public Property Get PredTypes() As Variant
    PredTypes = mPredTypes
End Property

' Restitue les décalages alignés sur les liens indexés pour éviter une recherche par couple d'identifiants.
Public Property Get PredLags() As Variant
    PredLags = mPredLags
End Property

' Restitue les bornes des liens complets de chaque tâche dans les tableaux propres au calcul planning.
Public Property Get CorePredOffsets() As Variant
    CorePredOffsets = mCorePredOffsets
End Property

' Restitue les indices des prédécesseurs du calcul planning ; un indice nul conserve le cas d'un identifiant absent à diagnostiquer.
Public Property Get CorePredNodes() As Variant
    CorePredNodes = mCorePredNodes
End Property

' Restitue les identifiants de prédécesseurs du calcul planning, y compris ceux nécessaires aux messages lorsqu'aucun nœud n'est résolu.
Public Property Get CorePredIds() As Variant
    CorePredIds = mCorePredIds
End Property

' Restitue les types de liens complets à appliquer par le calcul des tâches, sans nouvelle interprétation du texte saisi.
Public Property Get CorePredTypes() As Variant
    CorePredTypes = mCorePredTypes
End Property

' Restitue les décalages correspondant aux liens complets du calcul planning.
Public Property Get CorePredLags() As Variant
    CorePredLags = mCorePredLags
End Property

' Restitue la tâche parente à l'origine de chaque lien développé afin de conserver cette provenance dans les diagnostics.
Public Property Get CorePredSummarySourceIds() As Variant
    CorePredSummarySourceIds = mCorePredSummarySourceIds
End Property

' Restitue l'ordre de calcul des feuilles sous forme d'indices entiers directement utilisables avec les tableaux du réseau.
Public Property Get TopoNodes() As Variant
    TopoNodes = mTopoNodes
End Property

' Restitue le numéro de composante attribué à chaque feuille pour distinguer les réseaux indépendants.
Public Property Get ComponentByNode() As Variant
    ComponentByNode = mComponentByNode
End Property

' Donne le nombre de tâches indexées dans la structure compilée.
Public Property Get NodeCount() As Long
    NodeCount = mNodeCount
End Property

' Donne le nombre de feuilles retenues pour le réseau standard et son contrôle de couverture.
Public Property Get LeafCount() As Long
    LeafCount = mLeafCount
End Property

' Donne le nombre de liens atomiques des tableaux analytiques, distinct de la représentation complète des liens du calcul planning.
Public Property Get EdgeCount() As Long
    EdgeCount = mEdgeCount
End Property

' Donne le nombre de réseaux de feuilles indépendants déterminé pendant la compilation.
Public Property Get ComponentCount() As Long
    ComponentCount = mComponentCount
End Property

' Restitue l'indicateur transmis par le compilateur lorsque l'ordre topologique couvre les feuilles ; ne constitue pas une validation des dates calculées.
Public Property Get IsValid() As Boolean
    IsValid = mIsValid
End Property




