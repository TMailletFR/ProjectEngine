VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsParsedPlanningLink"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Nom et mission : clsParsedPlanningLink représente une dépendance déjà lue et normalisée depuis le réseau de planning.
' Responsabilité : conserver les deux extrémités, le type de lien, le décalage et les repères d'origine d'une ligne lue.
' Entrées : valeurs transmises à l'initialisation par le lecteur du réseau, y compris type brut, jeton source et origine du développement.
' Sorties : propriétés de lecture des valeurs conservées, sans accès supplémentaire aux feuilles.
' Interactions : mod_ParsedPlanningNetwork construit ces objets pour ses consommateurs de calcul et de diagnostic.
' Limites : ne valide pas elle-même la dépendance, ne calcule aucune date et n'écrit pas dans les tables ; les propriétés n'offrent pas de modification publique.


'===============================================================================
' DOMAINE / DOMAIN : Parsed Planning Network
'
' FR
' Encapsule l'etat et le contrat Parsed Planning Link sans exposer ses structures mutables.
' Ne porte aucune orchestration de workflow.
'
' EN
' Encapsulates Parsed Planning Link state and contract without exposing mutable internals.
' Owns no workflow orchestration.
'
' CONTRATS / CONTRACTS : RowIndex, SuccId, SuccWbs, PredId, PredWbs, RawLinkType, LinkType, Lag
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


Private mRowIndex As Long
Private mSuccId As String
Private mSuccWbs As String
Private mPredId As String
Private mPredWbs As String
Private mRawLinkType As String
Private mLinkType As String
Private mLag As Double
Private mRawToken As String
Private mExpandedFrom As String

' Reçoit du lecteur de réseau les attributs d'une dépendance et les mémorise ensemble, sans les recalculer ni les valider.
Friend Sub Initialize( _
    ByVal rowIndex As Long, _
    ByVal succId As String, _
    ByVal succWbs As String, _
    ByVal predId As String, _
    ByVal predWbs As String, _
    ByVal rawLinkType As String, _
    ByVal linkType As String, _
    ByVal lag As Double, _
    ByVal rawToken As String, _
    ByVal expandedFrom As String)

    mRowIndex = rowIndex
    mSuccId = succId
    mSuccWbs = succWbs
    mPredId = predId
    mPredWbs = predWbs
    mRawLinkType = rawLinkType
    mLinkType = linkType
    mLag = lag
    mRawToken = rawToken
    mExpandedFrom = expandedFrom

End Sub

' Expose le rang de la ligne source pour permettre aux diagnostics de retrouver la dépendance lue.
Public Property Get RowIndex() As Long
    RowIndex = mRowIndex
End Property

' Fournit l'identifiant du successeur auquel s'applique la dépendance.
Public Property Get SuccId() As String
    SuccId = mSuccId
End Property

' Fournit le repère WBS du successeur tel qu'il a été mémorisé à la lecture.
Public Property Get SuccWbs() As String
    SuccWbs = mSuccWbs
End Property

' Fournit l'identifiant du prédécesseur qui impose la relation au successeur.
Public Property Get PredId() As String
    PredId = mPredId
End Property

' Expose la WBS du prédécesseur pour situer la relation dans la hiérarchie du planning.
Public Property Get PredWbs() As String
    PredWbs = mPredWbs
End Property

' Restitue le type avant normalisation pour conserver la trace de la valeur source.
Public Property Get RawLinkType() As String
    RawLinkType = mRawLinkType
End Property

' Fournit le type normalisé que les consommateurs utilisent pour interpréter la dépendance.
Public Property Get LinkType() As String
    LinkType = mLinkType
End Property

' Expose le décalage numérique déjà lu pour que le moteur lui applique le calendrier approprié.
Public Property Get Lag() As Double
    Lag = mLag
End Property

' Restitue le jeton de prédécesseur d'origine afin de rattacher un diagnostic à la saisie source.
Public Property Get RawToken() As String
    RawToken = mRawToken
End Property

' Expose le repère d'origine conservé lors du développement du lien, sans en déduire une nouvelle relation.
Public Property Get ExpandedFrom() As String
    ExpandedFrom = mExpandedFrom
End Property

