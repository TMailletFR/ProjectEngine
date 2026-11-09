Attribute VB_Name = "mod_PEPresentation"
Option Explicit

' Nom et mission : mod_PEPresentation conserve les options communes de présentation des contrôles et le motif d'un éventuel retour au style classique.
' Responsabilité : il mémorise la préférence classique, l'injection volontaire d'une erreur d'initialisation et le dernier motif de repli signalé.
' Entrées : choix de style, commande de test d'échec et descriptions de repli fournies par les composants graphiques.
' Sorties : options de présentation consultables, erreur volontaire de laboratoire et motif de repli mémorisé.
' Interactions : les boutons et le style de console consultent ces choix et signalent leurs échecs de présentation.
' Limites : il ne dessine pas les contrôles et ne modifie pas les données du planning ; le mode d'échec est un outil de test explicite, pas une initialisation normale.

Private mClassic As Boolean, mInjectFailure As Boolean, mReason As String

' Fixe le style demandé et l'éventuelle erreur volontaire d'initialisation, puis efface le motif de repli précédent.
Public Sub PEPresentation_Configure(ByVal Classic As Boolean, Optional ByVal injectFailure As Boolean = False)
    mClassic = Classic: mInjectFailure = injectFailure: mReason = ""
End Sub

' Indique aux contrôles s'ils doivent choisir directement la présentation classique.
Public Function PEPresentation_ClassicRequested() As Boolean
    PEPresentation_ClassicRequested = mClassic
End Function

' Déclenche l'erreur récupérable de laboratoire seulement si le test d'échec a été explicitement activé.
Public Sub PEPresentation_CheckInitialization()
    If mInjectFailure Then Err.Raise vbObjectError + 626, , "Laboratory recoverable initialization failure"
End Sub

' Mémorise la raison fournie par un composant qui revient à une présentation de secours.
Public Sub PEPresentation_RecordFallback(ByVal reason As String)
    mReason = reason
End Sub

' Expose la dernière raison de repli pour l'observation et les tests de présentation.
Public Function PEPresentation_LastFallback() As String
    PEPresentation_LastFallback = mReason
End Function

' Sélectionne la présentation moderne sans injection d'échec pour les prochaines initialisations de contrôles.
Public Sub PEStyle_Modern()
    PEPresentation_Configure False
End Sub

' Demande directement la présentation classique pour les prochaines initialisations.
Public Sub PEStyle_Classic()
    PEPresentation_Configure True
End Sub

' Active explicitement le cas de laboratoire où l'initialisation moderne échoue, afin de vérifier le traitement de secours.
Public Sub PEStyle_Failure()
    PEPresentation_Configure False, True
End Sub
