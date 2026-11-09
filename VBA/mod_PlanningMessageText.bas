Attribute VB_Name = "mod_PlanningMessageText"
Option Explicit

' Nom et mission : mod_PlanningMessageText adapte les textes du catalogue au format bilingue existant des messages planning.
' Responsabilité : résoudre une même clé en français et en anglais avec les arguments propres à chaque langue, puis assembler les deux textes.
' Entrées : clé de message et objets facultatifs d'arguments français et anglais.
' Sorties : chaîne bilingue produite par BiMsg pour les consommateurs de messages et d'événements.
' Interactions : TextCatalog_Format remplace les paramètres ; BiMsg fournit le transport bilingue commun utilisé par la console et le journal.
' Limites : ne crée ni catalogue ni autorité de langue supplémentaire, ne journalise et n'affiche rien ; les deux langues restent matérialisées car elles participent à l'identité des événements.


' Adapter to existing bilingual event transport, not another catalog or owner.
' Both languages remain materialized because event hashes include both texts.

' Résout une clé de message dans les deux langues avec leurs arguments respectifs et les assemble au format bilingue commun. N'affiche pas le message et ne choisit pas lui-même une seule langue de présentation.
Public Function PlanningMessageText_Format( _
    ByVal messageKey As String, _
    Optional ByVal frenchArguments As Variant, _
    Optional ByVal englishArguments As Variant) As String

    Dim frenchNamedArguments As Object
    Dim englishNamedArguments As Object

    If IsObject(frenchArguments) Then Set frenchNamedArguments = frenchArguments
    If IsObject(englishArguments) Then Set englishNamedArguments = englishArguments

    PlanningMessageText_Format = BiMsg( _
        TextCatalog_Format(messageKey, TEXT_LANGUAGE_FR, frenchNamedArguments), _
        TextCatalog_Format(messageKey, TEXT_LANGUAGE_EN, englishNamedArguments))
End Function
