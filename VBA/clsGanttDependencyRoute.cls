VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsGanttDependencyRoute"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Nom et mission : clsGanttDependencyRoute représente en mémoire le trajet graphique d'une dépendance du Gantt.
' Responsabilité : conserve l'identité du lien, ses segments en points, leur indicateur de flèche, leur emprise et la visibilité du trajet.
' Entrées : prédécesseur, successeur, type et décalage du lien, puis coordonnées des segments construits par le moteur de rendu.
' Sorties : collection des segments et limites géométriques utilisées pour publier et mettre en cache les dépendances SVG.
' Interactions : alimentée par mod_GanttDependencyRenderer et consommée par mod_GanttDependencySvg.
' Limites : ne lit ni ne crée de forme Excel et ne décide pas du trajet ; la collection exposée reste une référence modifiable, pas une copie protégée.


'===============================================================================
' DOMAIN : Gantt dependency logical model
'
' Owns one canonical dependency route independently from Excel Shapes. Segment
' records use Gantt coordinates in points and retain terminal-arrow ownership.
'===============================================================================

Private mLinkId As String
Private mPredId As String
Private mSuccId As String
Private mLinkType As String
Private mLag As Double
Private mSegments As Collection
Private mMinX As Double
Private mMinY As Double
Private mMaxX As Double
Private mMaxY As Double
Private mHasBounds As Boolean
Private mVisible As Boolean


' Affecte l'identité et les caractéristiques du lien, le rend visible et prépare sa collection de segments.
Public Sub Initialize( _
    ByVal linkId As String, _
    ByVal predId As String, _
    ByVal succId As String, _
    ByVal linkType As String, _
    ByVal lag As Double)

    mLinkId = linkId
    mPredId = predId
    mSuccId = succId
    mLinkType = UCase$(Trim$(linkType))
    mLag = lag
    mVisible = True
    Set mSegments = New Collection

End Sub


' Ajoute un segment et étend son emprise ; si le segment est quasi nul, transmet sa flèche au dernier segment déjà présent au lieu de le conserver.
Public Sub AddSegment( _
    ByVal x1 As Double, _
    ByVal y1 As Double, _
    ByVal x2 As Double, _
    ByVal y2 As Double, _
    ByVal withArrow As Boolean)

    Dim segment As Object

    If mSegments Is Nothing Then Set mSegments = New Collection

    If Abs(x2 - x1) < 0.1 And Abs(y2 - y1) < 0.1 Then
        If withArrow And mSegments.Count > 0 Then
            Set segment = mSegments(mSegments.Count)
            segment("Arrow") = True
        End If
        Exit Sub
    End If

    Set segment = CreateObject("Scripting.Dictionary")
    segment("X1") = x1
    segment("Y1") = y1
    segment("X2") = x2
    segment("Y2") = y2
    segment("Arrow") = withArrow
    mSegments.Add segment

    IncludePoint x1, y1
    IncludePoint x2, y2

End Sub


' Étend les limites du tracé pour inclure un point, ou initialise ces limites au premier point rencontré.
Private Sub IncludePoint(ByVal xValue As Double, ByVal yValue As Double)

    If Not mHasBounds Then
        mMinX = xValue
        mMaxX = xValue
        mMinY = yValue
        mMaxY = yValue
        mHasBounds = True
        Exit Sub
    End If

    If xValue < mMinX Then mMinX = xValue
    If xValue > mMaxX Then mMaxX = xValue
    If yValue < mMinY Then mMinY = yValue
    If yValue > mMaxY Then mMaxY = yValue

End Sub


' Fournit l'identifiant stable utilisé pour enregistrer et retrouver ce tracé de dépendance.
Public Property Get LinkId() As String
    LinkId = mLinkId
End Property


' Expose l'identifiant de la tâche prédécesseur pour rapprocher le tracé des changements de cette tâche.
Public Property Get PredId() As String
    PredId = mPredId
End Property


' Expose l'identifiant du successeur auquel aboutit la dépendance.
Public Property Get SuccId() As String
    SuccId = mSuccId
End Property


' Fournit le type de relation normalisé enregistré avec le tracé.
Public Property Get LinkType() As String
    LinkType = mLinkType
End Property


' Restitue le décalage métier associé au lien, utilisé notamment pour sa signature de cache.
Public Property Get Lag() As Double
    Lag = mLag
End Property


' Donne accès à la collection réelle des segments pour leur sérialisation et leur contrôle.
Public Property Get Segments() As Collection
    Set Segments = mSegments
End Property


' Indique combien de segments non dégénérés composent actuellement le tracé.
Public Property Get SegmentCount() As Long
    If Not mSegments Is Nothing Then SegmentCount = mSegments.Count
End Property


' Fournit la limite gauche des points retenus pour calculer l'emprise de l'image.
Public Property Get MinX() As Double
    MinX = mMinX
End Property


' Fournit la limite supérieure des points du tracé dans les coordonnées du Gantt.
Public Property Get MinY() As Double
    MinY = mMinY
End Property


' Fournit la limite droite atteinte par les segments du lien.
Public Property Get MaxX() As Double
    MaxX = mMaxX
End Property


' Fournit la limite inférieure atteinte par les points du tracé.
Public Property Get MaxY() As Double
    MaxY = mMaxY
End Property


' Distingue un tracé dont l'emprise a été alimentée d'un conteneur encore sans point.
Public Property Get HasBounds() As Boolean
    HasBounds = mHasBounds
End Property


' Indique si ce trajet doit être inclus dans la production du document SVG.
Public Property Get Visible() As Boolean
    Visible = mVisible
End Property


' Change l'inclusion du trajet dans le rendu sans supprimer ses segments ni toucher à Excel.
Public Property Let Visible(ByVal value As Boolean)
    mVisible = value
End Property
