Attribute VB_Name = "mod_TextCatalogWelcome"
Option Explicit

' Nom et mission : mod_TextCatalogWelcome définit les textes de l'accueil et du choix de démarrage de ProjectEngine.
' Responsabilité : fournir les libellés français et anglais d'import, de nouveau projet, de découverte et de reprise des saisies.
' Entrées : aucune donnée de projet ; les textes et clés sont définis dans le composant.
' Sorties : tableau de définitions comprenant le message de brouillon et sa confirmation d'effacement.
' Interactions : le catalogue commun charge les définitions ; le service d'accueil choisit les messages et actions adaptés au projet.
' Limites : ne détecte pas les saisies, ne les efface pas et ne lance aucune action ; seul le texte de la confirmation est défini ici.



' Fournit les textes bilingues de l'accueil, y compris la reprise d'un projet commencé et la confirmation avant abandon des saisies du tutoriel.
Public Function TextCatalogWelcome_Definitions() As Variant
    TextCatalogWelcome_Definitions = Array( _
        Array("WELCOME.TITLE", "Welcome to ProjectEngine", "Bienvenue dans ProjectEngine"), _
        Array("WELCOME.MESSAGE", "You can import data from an existing ProjectEngine workbook or start a new project.", "Vous pouvez importer les données d'un ProjectEngine existant ou commencer un nouveau projet."), _
        Array("WELCOME.IMPORT", "Import existing project", "Importer un projet existant"), _
        Array("WELCOME.NEW", "Start a new project", "Commencer un nouveau projet"), _
        Array("WELCOME.TUTORIAL", "Discover ProjectEngine", "Découvrir ProjectEngine"), _
        Array("WELCOME.CONTINUE", "Continue the project", "Continuer le projet"), _
        Array("WELCOME.MESSAGE.DRAFT", "You have started entering your project. Continue keeps those inputs. Starting a new project clears them only after confirmation.", "Vous avez commencé à renseigner votre projet. Continuer conserve ces saisies. Commencer un nouveau projet les efface uniquement après confirmation."), _
        Array("WELCOME.NEW.DISCARD.CONFIRM", "Discard the data entered during the tutorial and start a new empty project?", "Effacer les données saisies pendant le tutoriel et commencer un nouveau projet vide ?"))
End Function
