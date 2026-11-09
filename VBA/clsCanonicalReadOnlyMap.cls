VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsCanonicalReadOnlyMap"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Nom et mission : clsCanonicalReadOnlyMap expose une copie consultable d'une carte d'identité canonique.
' Responsabilité : conserve des associations clé-valeur et leur règle de comparaison sans proposer de méthode publique de modification.
' Entrées : dictionnaire source transmis par le service d'identité lors de l'initialisation interne.
' Sorties : présence d'une clé, valeur associée, nombre d'entrées et tableaux des clés ou valeurs.
' Interactions : mod_CanonicalIdentityIndex crée cette vue pour partager ses correspondances sans exposer son dictionnaire modifiable.
' Limites : ne calcule pas les correspondances et ne synchronise pas la copie après initialisation ; l'accès à une clé absente renvoie Empty.


'===============================================================================
' DOMAINE / DOMAIN : Canonical Read Models
'
' FR
' Encapsule l'etat et le contrat Canonical Read Only Map sans exposer ses structures mutables.
' Ne porte aucune orchestration de workflow.
'
' EN
' Encapsulates Canonical Read Only Map state and contract without exposing mutable internals.
' Owns no workflow orchestration.
'
' CONTRATS / CONTRACTS : Exists, Item, Count, Keys, Items, CompareMode
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


Private mValues As Object

' Copie les associations et le mode de comparaison du dictionnaire source dans un stockage distinct réservé à la consultation.
Friend Sub InitializeFrom(ByVal source As Object)

    Dim key As Variant

    Set mValues = CreateObject("Scripting.Dictionary")
    mValues.CompareMode = source.CompareMode

    For Each key In source.Keys
        mValues(key) = source(key)
    Next key

End Sub

' Permet au consommateur de vérifier une correspondance sans accéder au dictionnaire interne.
Public Function Exists(ByVal key As Variant) As Boolean

    Exists = mValues.Exists(key)

End Function

' Retourne la valeur d'une clé existante, ou Empty si elle manque, sans ajouter cette clé au stockage.
Public Property Get Item(ByVal key As Variant) As Variant
Attribute Item.VB_UserMemId = 0

    If mValues.Exists(key) Then
        Item = mValues(key)
    Else
        Item = Empty
    End If

End Property

' Expose le nombre de correspondances présentes dans la copie consultable.
Public Property Get Count() As Long

    Count = mValues.Count

End Property

' Fournit le tableau des clés pour parcourir les correspondances sans méthode de modification.
Public Property Get Keys() As Variant

    Keys = mValues.Keys

End Property

' Fournit le tableau des valeurs de la copie d'identité.
Public Property Get Items() As Variant

    Items = mValues.Items

End Property

' Expose la règle de comparaison des clés reprise du dictionnaire source.
Public Property Get CompareMode() As VbCompareMethod

    CompareMode = mValues.CompareMode

End Property
