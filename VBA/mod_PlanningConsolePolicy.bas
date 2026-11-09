Attribute VB_Name = "mod_PlanningConsolePolicy"
Option Explicit

' Nom et mission : mod_PlanningConsolePolicy permet de capturer les messages de console sans interaction pendant une exécution explicitement instrumentée.
' Responsabilité : conserver l'activation de capture, son chemin et son contexte, écrire le fichier tabulé et compter les messages parcourus.
' Entrées : chemin de fichier, nom de contexte, collection de messages préparés pour l'affichage et titre de fenêtre.
' Sorties : fichier de capture tabulé avec en-tête, compte de messages et indicateur permettant au présentateur d'éviter la fenêtre modale.
' Interactions : le pont de diagnostic consulte cette politique avant l'affichage ; les harnais l'activent explicitement et la trace des boutons marque son activation.
' Limites : la capture n'est pas le parcours utilisateur normal ni le journal métier ; ses erreurs d'écriture sont absorbées, donc le compteur ne prouve pas à lui seul que le fichier est complet.


'===============================================================================
' DOMAINE / DOMAIN : Shared Infrastructure
'
' FR
' Centralise la decision d'affichage modal ou de capture non interactive de la console planning.
' Ne doit pas contourner les contrats publics des autres domaines.
'
' EN
' Centralizes the decision between modal display and noninteractive capture of the planning console.
' Must not bypass public contracts owned by other domains.
'
' CONTRATS / CONTRACTS : PlanningConsolePolicy_EnableNonInteractive, PlanningConsolePolicy_DisableNonInteractive, PlanningConsolePolicy_IsNonInteractive, PlanningConsolePolicy_GetCapturedMessageCount, PlanningConsolePolicy_CaptureDisplayMessages
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


Private gPlanningConsoleNonInteractive As Boolean
Private gPlanningConsoleCapturePath As String
Private gPlanningConsoleContext As String
Private gPlanningConsoleCapturedCount As Long

' Active la capture uniquement avec un chemin non vide, remet le compteur à zéro et recrée l'en-tête du fichier. Ce mode est demandé explicitement pour une exécution instrumentée.
Public Sub PlanningConsolePolicy_EnableNonInteractive( _
    ByVal capturePath As String, _
    Optional ByVal contextName As String = "")

    gPlanningConsoleCapturePath = capturePath
    gPlanningConsoleContext = contextName
    gPlanningConsoleCapturedCount = 0
    gPlanningConsoleNonInteractive = (Trim$(capturePath) <> "")

    If gPlanningConsoleNonInteractive Then
        PlanningConsolePolicy_WriteHeader
        RunButtonsTrace_Checkpoint "ConsolePolicy", "Noninteractive console capture enabled"
    End If

End Sub

' Désactive la capture et efface chemin, contexte et compteur afin de rendre au présentateur son comportement interactif ordinaire.
Public Sub PlanningConsolePolicy_DisableNonInteractive()

    If gPlanningConsoleNonInteractive Then
        RunButtonsTrace_Checkpoint "ConsolePolicy", "Noninteractive console capture disabled"
    End If

    gPlanningConsoleNonInteractive = False
    gPlanningConsoleCapturePath = vbNullString
    gPlanningConsoleContext = vbNullString
    gPlanningConsoleCapturedCount = 0

End Sub

' Expose le mode de capture que la présentation consulte pour choisir entre fenêtre de console et sortie non interactive.
Public Function PlanningConsolePolicy_IsNonInteractive() As Boolean

    PlanningConsolePolicy_IsNonInteractive = gPlanningConsoleNonInteractive

End Function

' Renvoie le nombre de messages parcourus depuis l'activation, sans relire le fichier ni garantir la réussite de chaque écriture.
Public Function PlanningConsolePolicy_GetCapturedMessageCount() As Long

    PlanningConsolePolicy_GetCapturedMessageCount = gPlanningConsoleCapturedCount

End Function

' Ajoute au fichier les champs disponibles des messages destinés à l'affichage avec leur contexte, et ferme le fichier même en cas d'erreur absorbée.
Public Sub PlanningConsolePolicy_CaptureDisplayMessages( _
    ByVal messages As Collection, _
    Optional ByVal windowTitle As String = "Planning console")

    Dim i As Long
    Dim item As Object
    Dim msgType As String
    Dim msgText As String
    Dim ackText As String
    Dim eventType As String
    Dim eventHash As String
    Dim fileNo As Integer

    If Not gPlanningConsoleNonInteractive Then Exit Sub
    If Trim$(gPlanningConsoleCapturePath) = "" Then Exit Sub
    If messages Is Nothing Then Exit Sub

    On Error GoTo SafeExit

    fileNo = FreeFile
    Open gPlanningConsoleCapturePath For Append As #fileNo

    For i = 1 To messages.Count
        Set item = messages(i)
        msgType = PlanningConsolePolicy_SafeString(item, "Type")
        msgText = PlanningConsolePolicy_SafeString(item, "Message")
        ackText = PlanningConsolePolicy_SafeString(item, "Acknowledged")
        eventType = PlanningConsolePolicy_SafeString(item, "EventType")
        eventHash = PlanningConsolePolicy_SafeString(item, "EventHash")

        gPlanningConsoleCapturedCount = gPlanningConsoleCapturedCount + 1

        Print #fileNo, _
            PlanningConsolePolicy_Tsv(CStr(gPlanningConsoleCapturedCount)) & vbTab & _
            PlanningConsolePolicy_Tsv(gPlanningConsoleContext) & vbTab & _
            PlanningConsolePolicy_Tsv(windowTitle) & vbTab & _
            PlanningConsolePolicy_Tsv(msgType) & vbTab & _
            PlanningConsolePolicy_Tsv(ackText) & vbTab & _
            PlanningConsolePolicy_Tsv(eventType) & vbTab & _
            PlanningConsolePolicy_Tsv(eventHash) & vbTab & _
            PlanningConsolePolicy_Tsv(msgText)
    Next i

SafeExit:
    On Error Resume Next
    If fileNo <> 0 Then Close #fileNo
    On Error GoTo 0

End Sub

' Initialise le fichier de capture en remplaçant son contenu par les noms des huit colonnes attendues.
Private Sub PlanningConsolePolicy_WriteHeader()

    Dim fileNo As Integer

    On Error GoTo SafeExit
    fileNo = FreeFile
    Open gPlanningConsoleCapturePath For Output As #fileNo
    Print #fileNo, "Index" & vbTab & "Context" & vbTab & "WindowTitle" & vbTab & _
        "Type" & vbTab & "Acknowledged" & vbTab & "EventType" & vbTab & _
        "EventHash" & vbTab & "Message"

SafeExit:
    On Error Resume Next
    If fileNo <> 0 Then Close #fileNo
    On Error GoTo 0

End Sub

' Lit un champ facultatif d'un message comme texte, en laissant une chaîne vide si l'objet, la clé ou la conversion manque.
Private Function PlanningConsolePolicy_SafeString( _
    ByVal item As Object, _
    ByVal keyName As String) As String

    On Error GoTo SafeExit
    If item Is Nothing Then Exit Function
    If item.Exists(keyName) Then PlanningConsolePolicy_SafeString = CStr(item(keyName))

SafeExit:
End Function

' Neutralise les tabulations et remplace les retours à la ligne par des séquences visibles pour conserver un message par ligne dans le fichier tabulé.
Private Function PlanningConsolePolicy_Tsv(ByVal value As String) As String

    PlanningConsolePolicy_Tsv = Replace(Replace(Replace(value, vbTab, " "), vbCr, "\r"), vbLf, "\n")

End Function
