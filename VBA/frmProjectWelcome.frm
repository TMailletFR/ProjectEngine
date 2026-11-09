VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmProjectWelcome 
   ClientHeight    =   7800
   ClientLeft      =   930
   ClientTop       =   3705
   ClientWidth     =   11400
   OleObjectBlob   =   "frmProjectWelcome.frx":0000
End
Attribute VB_Name = "frmProjectWelcome"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

' Nom et mission : frmProjectWelcome présente les choix de démarrage et de reprise du projet.
' Responsabilité : affiche les textes reçus et mémorise le choix de l'utilisateur avant de masquer la fenêtre.
' Entrées : titre, message, libellés des actions et autorisation de poursuivre une session existante.
' Sorties : SelectedAction vaut IMPORT, NEW, TUTORIAL ou CONTINUE selon le bouton choisi ; une fermeture simple conserve le choix vide initial.
' Interactions : mod_ProjectWelcome interprète le choix ; PEConsolePresentation et le style d'accueil assurent la présentation des commandes.
' Limites : n'importe ni ne crée elle-même un planning ; les anciens noms de boutons de console ne désignent pas ici des opérations sur l'historique ou les acquittements.

Private mPE As PEConsolePresentation

Private mSelectedAction As String


' Permet au service d'accueil de lire le choix mémorisé après la fermeture de la fenêtre.
Public Property Get SelectedAction() As String
    SelectedAction = mSelectedAction
End Property


' Prépare les textes et les choix de démarrage, rend la reprise disponible si autorisée et choisit la commande clavier par défaut.
Public Sub LoadWelcome(ByVal title As String, ByVal message As String, _
                       ByVal importLabel As String, ByVal newLabel As String, ByVal closeLabel As String, _
                       Optional ByVal canContinue As Boolean = False)
    PEBegin
    mSelectedAction = ""
    Me.caption = title
    Me.width = 640
    Me.height = 324
    Me.BackColor = RGB(247, 248, 250)
    Me.StartUpPosition = 1
    lblTitle.caption = title
    lblTitle.left = 24: lblTitle.top = 18
    lblTitle.width = 580: lblTitle.height = 24
    lblTitle.font.name = "Segoe UI": lblTitle.font.size = 12: lblTitle.font.bold = True
    lblTitle.BackStyle = fmBackStyleTransparent
    lblCounter.Visible = False
    lblMessageType.Visible = False
    chkWarningAck.Visible = False
    cmdClearAck.Visible = False
    cmdClearHistory.Visible = False
    txtMessage.text = message
    txtMessage.left = 24: txtMessage.top = 60
    txtMessage.width = 580: txtMessage.height = 105
    txtMessage.Multiline = True: txtMessage.WordWrap = True: txtMessage.Locked = True
    txtMessage.font.name = "Segoe UI": txtMessage.font.size = 11
    txtMessage.BackColor = RGB(247, 248, 250)
    txtMessage.SpecialEffect = fmSpecialEffectFlat
    txtMessage.ScrollBars = fmScrollBarsNone
    ConfigureButton cmdPrevious, importLabel, 24, 210
    ConfigureButton cmdNext, newLabel, 246, 220
    ConfigureButton cmdClose, closeLabel, 478, 126
    ConfigureButton cmdClearAck, TextCatalog_Get("WELCOME.TUTORIAL", Settings_GetGlobalDisplayLanguage()), 24, 210
    cmdClearAck.top = 234
    cmdClearAck.Visible = True
    ConfigureButton cmdClearHistory, TextCatalog_Get("WELCOME.CONTINUE", Settings_GetGlobalDisplayLanguage()), 246, 220
    cmdClearHistory.top = 234
    cmdClearHistory.Visible = canContinue
    cmdNext.Default = Not canContinue
    cmdClearHistory.Default = canContinue
    cmdClose.Cancel = True
    PEWelcome_Compact Me
    PESync
End Sub


' Applique le libellé et les dimensions de base à une commande de la fenêtre d'accueil.
Private Sub ConfigureButton(ByVal Button As Object, ByVal caption As String, ByVal left As Single, ByVal width As Single)
    Button.caption = caption
    Button.left = left: Button.top = 192
    Button.width = width: Button.height = 32
    Button.font.name = "Segoe UI": Button.font.size = 10
    Button.Enabled = True
End Sub


' Mémorise le choix d'importer un projet puis masque la fenêtre ; ne lance pas l'import.
Private Sub cmdPrevious_Click()
    mSelectedAction = "IMPORT"
    PEEnd
    Me.Hide
End Sub


' Mémorise le choix de créer un nouveau projet et rend la main au service d'accueil.
Private Sub cmdNext_Click()
    mSelectedAction = "NEW"
    PEEnd
    Me.Hide
End Sub


' Ferme la présentation et masque l'accueil sans choisir d'action supplémentaire.
Private Sub cmdClose_Click()
    PEEnd
    Me.Hide
End Sub


' Sélectionne le tutoriel puis masque l'accueil ; malgré son nom hérité, n'efface aucun acquittement.
Private Sub cmdClearAck_Click()
    mSelectedAction = "TUTORIAL"
    PEEnd
    Me.Hide
End Sub


' Sélectionne la poursuite du projet puis masque l'accueil ; n'efface pas l'historique.
Private Sub cmdClearHistory_Click()
    mSelectedAction = "CONTINUE"
    PEEnd
    Me.Hide
End Sub


' Traite la croix comme une fermeture par masquage avec libération de la présentation des boutons.
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode <> vbFormControlMenu Then PEEnd
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        PEEnd
    Me.Hide
    End If
End Sub



















































































































































' Restaure les boutons de référence avant de modifier les commandes de l'accueil.
Private Sub PEBegin()
    If Not mPE Is Nothing Then mPE.BeginUpdate
End Sub

' Installe puis synchronise la présentation commune avec les choix nouveau projet et reprise comme commandes principales possibles.
Private Sub PESync()
    If mPE Is Nothing Then
        Set mPE = New PEConsolePresentation
        mPE.Attach Me, Array("cmdPrevious", "cmdNext", "cmdClose", "cmdClearAck", "cmdClearHistory"), "cmdNext|cmdClearHistory"
    End If
    PEConsole_Theme Me
    mPE.Sync
End Sub

' Détache et libère la présentation des commandes d'accueil avant de rendre la main.
Private Sub PEEnd()
    If Not mPE Is Nothing Then mPE.Detach
    Set mPE = Nothing
End Sub

' Transmet le nom du contrôle survolé pour que la présentation retire les autres états de survol.
Public Sub PEHover(ByVal name As String)
    If Not mPE Is Nothing Then mPE.Hover name
End Sub

' Retire le survol des commandes quand le pointeur passe sur le fond de la fenêtre.
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    PEHover ""
End Sub

' Active par le relais clavier le choix par défaut déterminé lors de la préparation de l'accueil.
Private Sub peDefault_Click()
    If Not mPE Is Nothing Then mPE.InvokeDefault
End Sub

' Transmet l'annulation clavier à la commande de fermeture de l'accueil.
Private Sub peCancel_Click()
    If Not mPE Is Nothing Then mPE.InvokeCancel
End Sub

' Rattache les activations des boutons projetés aux véritables actions d'import, création, tutoriel, reprise ou fermeture.
Public Sub PEInvoke(ByVal name As String)
    Select Case name
        Case "cmdPrevious": cmdPrevious_Click
        Case "cmdNext": cmdNext_Click
        Case "cmdClose": cmdClose_Click
        Case "cmdClearAck": cmdClearAck_Click
        Case "cmdClearHistory": cmdClearHistory_Click
    End Select
End Sub


' Reporte le focus du relais clavier sur la présentation du choix d'import.
Private Sub peFocus_cmdPrevious_Enter()
    If Not mPE Is Nothing Then mPE.FocusChanged "cmdPrevious", True
End Sub

' Retire l'état de focus du choix d'import lorsque son relais clavier est quitté.
Private Sub peFocus_cmdPrevious_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Not mPE Is Nothing Then mPE.FocusChanged "cmdPrevious", False
End Sub


' Met en évidence le choix nouveau projet quand son relais reçoit le focus.
Private Sub peFocus_cmdNext_Enter()
    If Not mPE Is Nothing Then mPE.FocusChanged "cmdNext", True
End Sub

' Informe la présentation que le choix nouveau projet perd le focus clavier.
Private Sub peFocus_cmdNext_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Not mPE Is Nothing Then mPE.FocusChanged "cmdNext", False
End Sub


' Signale l'arrivée du focus clavier sur la commande de fermeture de l'accueil.
Private Sub peFocus_cmdClose_Enter()
    If Not mPE Is Nothing Then mPE.FocusChanged "cmdClose", True
End Sub

' Efface l'indication de focus de la commande de fermeture quand son relais est quitté.
Private Sub peFocus_cmdClose_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Not mPE Is Nothing Then mPE.FocusChanged "cmdClose", False
End Sub


' Signale le focus du relais correspondant au choix tutoriel, malgré le nom hérité du contrôle.
Private Sub peFocus_cmdClearAck_Enter()
    If Not mPE Is Nothing Then mPE.FocusChanged "cmdClearAck", True
End Sub

' Retire l'indication de focus du choix tutoriel lorsque son relais est quitté.
Private Sub peFocus_cmdClearAck_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Not mPE Is Nothing Then mPE.FocusChanged "cmdClearAck", False
End Sub


' Reporte sur le choix continuer le focus reçu par son relais clavier.
Private Sub peFocus_cmdClearHistory_Enter()
    If Not mPE Is Nothing Then mPE.FocusChanged "cmdClearHistory", True
End Sub

' Retire le focus visuel du choix continuer lors de la sortie de son relais clavier.
Private Sub peFocus_cmdClearHistory_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Not mPE Is Nothing Then mPE.FocusChanged "cmdClearHistory", False
End Sub


' Permet au service appelant de libérer explicitement la présentation de l'accueil.
Public Sub PERelease()
    PEEnd
End Sub

' Réapplique la présentation des commandes sans modifier les textes ou le choix mémorisé.
Public Sub PERefresh()
    PEBegin
    PESync
End Sub


