Attribute VB_Name = "mod_RunButtonsTrace"
Option Explicit

' Nom et mission : mod_RunButtonsTrace permet de suivre les étapes des commandes et de la console dans un fichier texte.
' Responsabilité : conserve l'activation de la trace, le chemin de sortie, le nom de commande et la numérotation des points de passage.
' Entrées : activation explicite avec chemin, puis domaine et détail de chaque point de passage.
' Sorties : lignes horodatées ajoutées au fichier configuré.
' Interactions : les commandes et le circuit de console placent des points de passage pour localiser une attente ou une interruption.
' Limites : n'agit ni sur le calcul ni sur l'historique métier ; les erreurs d'écriture de trace sont ignorées pour ne pas bloquer l'opération observée.


'===============================================================================
' DOMAINE / DOMAIN : Shared Infrastructure
'
' FR
' Capture les checkpoints techniques du domaine lorsque la trace est explicitement activee.
' Est desactive par defaut et ne modifie pas le workflow trace.
'
' EN
' Captures domain technical checkpoints when tracing is explicitly enabled.
' Is disabled by default and does not alter the traced workflow.
'
' CONTRATS / CONTRACTS : RunButtonsTrace_Enable, RunButtonsTrace_Disable, RunButtonsTrace_Checkpoint
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Aucun / None
'===============================================================================


Private gRunButtonsTraceEnabled As Boolean
Private gRunButtonsTracePath As String
Private gRunButtonsTraceMacro As String
Private gRunButtonsTraceStep As Long

' Configure une trace explicite, remet sa séquence à zéro et inscrit le premier point si le chemin est renseigné.
Public Sub RunButtonsTrace_Enable(ByVal tracePath As String, Optional ByVal macroName As String = "")

    gRunButtonsTracePath = tracePath
    gRunButtonsTraceMacro = macroName
    gRunButtonsTraceStep = 0
    gRunButtonsTraceEnabled = (Trim$(tracePath) <> "")
    RunButtonsTrace_Checkpoint "Trace", "Enabled"

End Sub

' Inscrit la fin de trace si elle est active, puis efface son activation et son contexte de sortie.
Public Sub RunButtonsTrace_Disable()

    RunButtonsTrace_Checkpoint "Trace", "Disabled"
    gRunButtonsTraceEnabled = False
    gRunButtonsTracePath = vbNullString
    gRunButtonsTraceMacro = vbNullString
    gRunButtonsTraceStep = 0

End Sub

' Ajoute au fichier actif une étape numérotée avec heure, commande, domaine et détail, sans interrompre le produit si cette écriture échoue.
Public Sub RunButtonsTrace_Checkpoint(ByVal domain As String, ByVal detail As String)

    Dim fileNo As Integer
    Dim lineText As String

    If Not gRunButtonsTraceEnabled Then Exit Sub
    If Trim$(gRunButtonsTracePath) = "" Then Exit Sub

    On Error Resume Next
    gRunButtonsTraceStep = gRunButtonsTraceStep + 1
    lineText = Format$(Now, "yyyy-mm-dd hh:nn:ss") & _
        " | TRACE " & Format$(gRunButtonsTraceStep, "000") & _
        " | Macro=" & gRunButtonsTraceMacro & _
        " | Domain=" & domain & _
        " | " & detail

    fileNo = FreeFile
    Open gRunButtonsTracePath For Append As #fileNo
    Print #fileNo, lineText
    Close #fileNo
    On Error GoTo 0

End Sub
