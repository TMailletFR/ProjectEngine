VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmPlanningMessages 
   ClientHeight    =   7800
   ClientLeft      =   930
   ClientTop       =   3705
   ClientWidth     =   11400
   OleObjectBlob   =   "frmPlanningMessages.frx":0000
End
Attribute VB_Name = "frmPlanningMessages"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

' Nom et mission : frmPlanningMessages présente les diagnostics du planning dans une fenêtre parcourable message par message.
' Responsabilité : gère le message sélectionné, sa présentation, les commandes de navigation et l'action d'acquittement des avertissements autorisés.
' Entrées : collection de messages, titre éventuel, langue de l'historique et état des acquittements.
' Sorties : fenêtre de consultation et demandes explicites d'acquittement ou d'effacement aux services de l'historique.
' Interactions : MessageEngine prépare les messages affichables ; les services PlanningMessage et EventHistory gèrent leur état ; PEConsolePresentation adapte les boutons.
' Limites : ne calcule pas le planning et ne journalise pas les diagnostics ; délègue bien le filtrage lors du chargement, contrairement à l'ancienne description du formulaire.

Private mPE As PEConsolePresentation

'===============================================================================
' DOMAINE / DOMAIN : Planning Console UI
'
' FR
' Affiche les messages planning, la navigation et les actions ACK dans la console modale.
' Ne prepare pas, ne filtre pas et ne journalise pas les diagnostics.
'
' EN
' Displays planning messages, navigation and ACK actions in the modal console.
' Does not prepare, filter or log diagnostics.
'
' CONTRATS / CONTRACTS : LoadMessages
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : UserForm_Initialize
'===============================================================================

Private mItems As Collection
Private mTitle As String
Private mIndex As Long
Private mLoadingMessage As Boolean

' Fait préparer les messages affichables par MessageEngine, choisit le titre et initialise la fenêtre sur le premier message.
Public Sub LoadMessages( _
    ByVal messages As Collection, _
    Optional ByVal windowTitle As String = vbNullString)

    Set mItems = MessageEngine_PrepareDisplayMessages(messages)
    If Len(windowTitle) = 0 Then
        mTitle = TextCatalog_Get("CONSOLE.WINDOW.TITLE", EventHistory_CurrentLanguage())
    Else
        mTitle = windowTitle
    End If
    mIndex = 1

    PEBegin
    ApplyFormLayout
    CenterFormOnExcel
    RenderCurrentMessage

End Sub

' Force le rafraîchissement visuel du formulaire préparé juste avant son affichage.
Public Sub PrepareForImmediateShow()

    Me.Repaint

End Sub

' Recule d'un message si la sélection n'est pas déjà au début de la collection.
Private Sub cmdPrevious_Click()

    If mItems Is Nothing Then Exit Sub
    If mItems.count = 0 Then Exit Sub

    If mIndex > 1 Then
        mIndex = mIndex - 1
        RenderCurrentMessage
    End If

End Sub

' Avance d'un message sans dépasser la fin de la collection.
Private Sub cmdNext_Click()

    If mItems Is Nothing Then Exit Sub
    If mItems.count = 0 Then Exit Sub

    If mIndex < mItems.count Then
        mIndex = mIndex + 1
        RenderCurrentMessage
    End If

End Sub

' Libère la présentation des boutons et masque la fenêtre sans décharger elle-même le formulaire.
Private Sub cmdClose_Click()

    PEEnd
    Me.Hide

End Sub


' Intercepte la croix pour masquer la fenêtre après nettoyage de la présentation, au lieu de laisser Excel la décharger directement.
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode <> vbFormControlMenu Then PEEnd
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        PEEnd
    Me.Hide
    End If
End Sub

' Affiche le texte localisé du message sélectionné, sa gravité, son acquittement et les commandes disponibles ; prévoit aussi le cas d'une collection vide.
Private Sub RenderCurrentMessage()

    Dim item As Object
    Dim msgType As String
    PEBegin

    If mItems Is Nothing Then Exit Sub

    If mItems.count = 0 Then
        lblTitle.caption = TextCatalog_Get("CONSOLE.SECTION.MESSAGES", EventHistory_CurrentLanguage())
        lblCounter.caption = TextCatalog_Get("CONSOLE.EMPTY.COUNTER", EventHistory_CurrentLanguage())
        lblMessageType.caption = ""
        txtMessage.text = ""
        cmdPrevious.Enabled = False
        cmdNext.Enabled = False
        chkWarningAck.Visible = False
        PESync
        Exit Sub
    End If

    If mIndex < 1 Then mIndex = 1
    If mIndex > mItems.count Then mIndex = mItems.count

    Set item = mItems(mIndex)
    msgType = UCase$(Trim$(CStr(item("Type"))))
    If MessageIsWarning(msgType) Then item("Acknowledged") = PlanningMessage_IsAcknowledged(item)

    lblTitle.caption = TextCatalog_Get("CONSOLE.SECTION.MESSAGES", EventHistory_CurrentLanguage())
    lblCounter.caption = BuildCategoryProgressCaption(msgType)

    mLoadingMessage = True
    ApplyMessageTypeVisual msgType
    ApplyAckControlVisual item, msgType
    mLoadingMessage = False

    txtMessage.text = FormatPlanningConsoleMessageForCurrentLanguage(CStr(item("Message")))

    cmdPrevious.Enabled = (mIndex > 1)
    cmdNext.Enabled = (mIndex < mItems.count)
    PESync

End Sub

' Choisit le libellé et les couleurs de gravité, avec une présentation atténuée pour un avertissement déjà acquitté.
Private Sub ApplyMessageTypeVisual(ByVal msgType As String)

    Select Case UCase$(Trim$(msgType))

        Case "STOP", "ERROR"
            lblMessageType.caption = TextCatalog_Get("CONSOLE.SEVERITY.STOP", EventHistory_CurrentLanguage())
            lblMessageType.ForeColor = RGB(156, 0, 6)
            lblMessageType.BackColor = RGB(255, 235, 238)

        Case "WARNING"
            If CurrentMessageAcknowledged() Then
                lblMessageType.caption = TextCatalog_Get("CONSOLE.SEVERITY.WARNING", EventHistory_CurrentLanguage())
                lblMessageType.ForeColor = RGB(92, 74, 0)
                lblMessageType.BackColor = RGB(236, 232, 214)
            Else
                lblMessageType.caption = TextCatalog_Get("CONSOLE.SEVERITY.WARNING", EventHistory_CurrentLanguage())
                lblMessageType.ForeColor = RGB(156, 101, 0)
                lblMessageType.BackColor = RGB(255, 248, 225)
            End If

        Case "INFO"
            lblMessageType.caption = TextCatalog_Get("CONSOLE.SEVERITY.INFO", EventHistory_CurrentLanguage())
            lblMessageType.ForeColor = RGB(0, 97, 0)
            lblMessageType.BackColor = RGB(232, 245, 233)

        Case Else
            lblMessageType.caption = msgType
            ApplyMessageTypeBadgeLayout
            lblMessageType.ForeColor = RGB(60, 60, 60)
            lblMessageType.BackColor = RGB(240, 240, 240)

    End Select

End Sub

' Lit l'état d'acquittement du message sélectionné et retourne faux si la sélection n'est pas exploitable.
Private Function CurrentMessageAcknowledged() As Boolean

    Dim item As Object

    On Error GoTo SafeExit

    If mItems Is Nothing Then Exit Function
    If mIndex < 1 Or mIndex > mItems.count Then Exit Function
    If TypeName(mItems(mIndex)) <> "Dictionary" Then Exit Function

    Set item = mItems(mIndex)
    CurrentMessageAcknowledged = CBool(item("Acknowledged"))

SafeExit:
End Function

' Réserve les comportements d'acquittement au type WARNING, en ignorant casse et espaces périphériques.
Private Function MessageIsWarning(ByVal msgType As String) As Boolean

    MessageIsWarning = (UCase$(Trim$(msgType)) = "WARNING")

End Function

' N'affiche la case d'acquittement que pour un avertissement autorisé et y reporte l'état détenu par le service commun.
Private Sub ApplyAckControlVisual( _
    ByVal item As Object, _
    ByVal msgType As String)

    If Not MessageIsWarning(msgType) Then
        chkWarningAck.Visible = False
        Exit Sub
    End If

    chkWarningAck.Visible = PlanningMessage_CanAcknowledge(item)
    chkWarningAck.value = PlanningMessage_IsAcknowledged(item)
    chkWarningAck.caption = TextCatalog_Get("CONSOLE.COMMAND.HIDE_WARNING", EventHistory_CurrentLanguage())

End Sub

' Transmet le choix d'acquittement au service dédié, relit l'état effectif et actualise le badge sans traiter les changements provoqués par le chargement.
Private Sub chkWarningAck_Click()

    Dim item As Object

    If mLoadingMessage Then Exit Sub
    If mItems Is Nothing Then Exit Sub
    If mIndex < 1 Or mIndex > mItems.count Then Exit Sub
    If TypeName(mItems(mIndex)) <> "Dictionary" Then Exit Sub

    Set item = mItems(mIndex)
    If Not PlanningMessage_CanAcknowledge(item) Then Exit Sub

    SetPlanningWarningAckState item, CBool(chkWarningAck.value)
    item("Acknowledged") = PlanningMessage_IsAcknowledged(item)

    mLoadingMessage = True
    chkWarningAck.value = CBool(item("Acknowledged"))
    mLoadingMessage = False

    ApplyMessageTypeVisual CStr(item("Type"))
    PEConsole_Badge Me

End Sub

' Efface les acquittements via leur service puis réaffiche le message courant ; ne vide pas la collection du formulaire.
Private Sub cmdClearAck_Click()

    ClearPlanningWarningAcknowledgements
    RenderCurrentMessage

End Sub

' Demande l'effacement de l'historique puis réaffiche le message courant sans reconstruire la collection chargée.
Private Sub cmdClearHistory_Click()

    ClearPlanningEventHistory
    RenderCurrentMessage

End Sub

' Confie à MessageEngine le compteur par gravité dans la langue de l'historique.
Private Function BuildCategoryProgressCaption(ByVal currentType As String) As String

    BuildCategoryProgressCaption = MessageEngine_BuildCategoryProgressCaption( _
        mItems, _
        mIndex, _
        currentType, _
        EventHistory_CurrentLanguage())

End Function

' Dimensionne la fenêtre selon les messages et place texte, badge, compteur et commandes avec les libellés localisés.
Private Sub ApplyFormLayout()

    Dim formW As Single
    Dim formH As Single
    Dim margin As Single
    Dim headerTop As Single
    Dim headerH As Single
    Dim textTop As Single
    Dim textH As Single
    Dim footerH As Single
    Dim buttonTop As Single
    Dim buttonW As Single
    Dim buttonH As Single
    Dim gap As Single

    margin = 24
    headerTop = 18
    headerH = 42
    footerH = 50
    buttonW = 138
    buttonH = 30
    gap = 14

    PEMessageLayout_Calculate Me, mItems, formW, formH


    Me.caption = mTitle
    Me.StartUpPosition = 0
    Me.width = formW
    Me.height = formH
    Me.BackColor = RGB(247, 248, 250)

    lblTitle.left = margin
    lblTitle.top = headerTop
    lblTitle.width = 130
    lblTitle.height = 18
    lblTitle.caption = TextCatalog_Get("CONSOLE.SECTION.MESSAGES", EventHistory_CurrentLanguage())
    lblTitle.font.name = "Segoe UI"
    lblTitle.font.size = 10
    lblTitle.font.bold = True
    lblTitle.ForeColor = RGB(35, 35, 35)
    lblTitle.BackStyle = fmBackStyleTransparent

    lblMessageType.left = margin + 8
    lblMessageType.top = headerTop + 22 + 4
    lblMessageType.width = 110
    lblMessageType.height = 28
    lblMessageType.TextAlign = fmTextAlignCenter
    lblMessageType.font.name = "Segoe UI"
    lblMessageType.font.size = 10.66667
    lblMessageType.font.bold = True
    lblMessageType.BorderStyle = fmBorderStyleSingle
    lblMessageType.SpecialEffect = fmSpecialEffectFlat
    lblMessageType.WordWrap = False
    lblMessageType.AutoSize = False

    lblCounter.left = margin + 150
    lblCounter.top = headerTop
    lblCounter.width = Me.InsideWidth - (2 * margin) - 150
    lblCounter.height = 18
    lblCounter.TextAlign = fmTextAlignRight
    lblCounter.font.name = "Segoe UI"
    lblCounter.font.size = 10
    lblCounter.font.bold = True
    lblCounter.ForeColor = RGB(35, 35, 35)
    lblCounter.BackStyle = fmBackStyleTransparent

    textTop = headerTop + 22 + 28 + 8
    textH = Me.InsideHeight - textTop - footerH

    If textH < 24 Then textH = 24

    txtMessage.left = margin
    txtMessage.top = textTop
    txtMessage.width = Me.InsideWidth - (2 * margin)
    txtMessage.height = textH
    txtMessage.Multiline = True
    txtMessage.ScrollBars = fmScrollBarsVertical
    txtMessage.Locked = True
    txtMessage.WordWrap = True
    txtMessage.BorderStyle = fmBorderStyleSingle
    txtMessage.SpecialEffect = fmSpecialEffectFlat
    txtMessage.BackColor = RGB(247, 248, 250)
    txtMessage.ForeColor = RGB(25, 25, 25)
    txtMessage.font.name = "Segoe UI"
    txtMessage.font.size = 9

    buttonTop = txtMessage.top + txtMessage.height + 10

    cmdPrevious.left = margin
    cmdPrevious.top = buttonTop
    cmdPrevious.width = buttonW
    cmdPrevious.height = buttonH
    cmdPrevious.caption = TextCatalog_Get("CONSOLE.COMMAND.PREVIOUS", EventHistory_CurrentLanguage())
    cmdPrevious.font.name = "Segoe UI"
    cmdPrevious.font.size = 9

    cmdNext.left = cmdPrevious.left + buttonW + gap
    cmdNext.top = buttonTop
    cmdNext.width = buttonW
    cmdNext.height = buttonH
    cmdNext.caption = TextCatalog_Get("CONSOLE.COMMAND.NEXT", EventHistory_CurrentLanguage())
    cmdNext.font.name = "Segoe UI"
    cmdNext.font.size = 9

    cmdClose.left = Me.InsideWidth - margin - buttonW
    cmdClose.top = buttonTop
    cmdClose.width = buttonW
    cmdClose.height = buttonH
    cmdClose.caption = TextCatalog_Get("CONSOLE.COMMAND.CLOSE", EventHistory_CurrentLanguage())
    cmdClose.font.name = "Segoe UI"
    cmdClose.font.size = 9

    chkWarningAck.left = lblMessageType.left + lblMessageType.width + 10
    chkWarningAck.top = lblMessageType.top + 5
    chkWarningAck.width = 92
    chkWarningAck.height = 18
    chkWarningAck.caption = TextCatalog_Get("CONSOLE.COMMAND.HIDE_WARNING", EventHistory_CurrentLanguage())
    chkWarningAck.font.name = "Segoe UI"
    chkWarningAck.font.size = 9
    chkWarningAck.BackStyle = fmBackStyleTransparent
    chkWarningAck.Visible = False

    cmdClearAck.Visible = False
    cmdClearHistory.Visible = False
    cmdClose.Cancel = True

End Sub

' Centre la fenêtre sur Excel et corrige une position négative pour éviter un affichage hors écran.
Private Sub CenterFormOnExcel()

    On Error GoTo SafeExit

    Me.StartUpPosition = 0

    Me.left = Application.left + ((Application.width - Me.width) / 2)
    Me.top = Application.top + ((Application.height - Me.height) / 2)

    If Me.left < 0 Then Me.left = 20
    If Me.top < 0 Then Me.top = 20

SafeExit:
End Sub

' Prépare la taille et l'alignement du badge de gravité dès la création du formulaire.
Private Sub UserForm_Initialize()

    ApplyMessageTypeBadgeLayout

End Sub

' Donne au badge une hauteur fixe et un texte centré sans retour à la ligne, en conservant son centrage vertical si nécessaire.
Private Sub ApplyMessageTypeBadgeLayout()

    Const BADGE_HEIGHT As Single = 20

    Dim oldTop As Single
    Dim oldHeight As Single

    On Error Resume Next

    With lblMessageType

        oldTop = .top
        oldHeight = .height

        .AutoSize = False
        .WordWrap = False
        .TextAlign = fmTextAlignCenter

        .height = BADGE_HEIGHT

        If oldHeight > BADGE_HEIGHT Then
            .top = oldTop + ((oldHeight - BADGE_HEIGHT) / 2)
        End If

        .font.bold = True
        .font.size = 9

        .BorderStyle = fmBorderStyleSingle
        .SpecialEffect = fmSpecialEffectFlat

    End With

    On Error GoTo 0

End Sub









' Rend aux boutons de référence leurs propriétés avant une modification de la présentation.
Private Sub PEBegin()
    If Not mPE Is Nothing Then mPE.BeginUpdate
End Sub

' Installe au besoin la présentation commune, synchronise les boutons et actualise le thème ainsi que le badge.
Private Sub PESync()
    If mPE Is Nothing Then
        Set mPE = New PEConsolePresentation
        mPE.Attach Me, Array("cmdPrevious", "cmdNext", "cmdClose", "cmdClearAck", "cmdClearHistory"), "cmdNext"
    End If
    PEConsole_Theme Me
    mPE.Sync
    PEConsole_Badge Me
End Sub

' Détache la présentation et retire le badge ajouté au formulaire lors de sa fermeture.
Private Sub PEEnd()
    If Not mPE Is Nothing Then mPE.Detach
    Set mPE = Nothing
    PEConsole_ClearBadge Me
End Sub

' Transmet le contrôle survolé au gestionnaire commun pour nettoyer les autres états de survol.
Public Sub PEHover(ByVal name As String)
    If Not mPE Is Nothing Then mPE.Hover name
End Sub

' Efface les états de survol des boutons quand le pointeur revient sur le fond du formulaire.
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    PEHover ""
End Sub

' Relaie la commande clavier par défaut au bouton actif choisi par la présentation commune.
Private Sub peDefault_Click()
    If Not mPE Is Nothing Then mPE.InvokeDefault
End Sub

' Relaie l'annulation clavier à la commande de fermeture retenue par la présentation.
Private Sub peCancel_Click()
    If Not mPE Is Nothing Then mPE.InvokeCancel
End Sub

' Distribue une activation de bouton projeté vers l'action réelle de navigation, fermeture ou effacement correspondante.
Public Sub PEInvoke(ByVal name As String)
    Select Case name
        Case "cmdPrevious": cmdPrevious_Click
        Case "cmdNext": cmdNext_Click
        Case "cmdClose": cmdClose_Click
        Case "cmdClearAck": cmdClearAck_Click
        Case "cmdClearHistory": cmdClearHistory_Click
    End Select
End Sub


' Signale que le relais clavier du bouton précédent reçoit le focus pour actualiser son état visuel.
Private Sub peFocus_cmdPrevious_Enter()
    If Not mPE Is Nothing Then mPE.FocusChanged "cmdPrevious", True
End Sub

' Retire l'état de focus visuel du bouton précédent lorsque son relais clavier est quitté.
Private Sub peFocus_cmdPrevious_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Not mPE Is Nothing Then mPE.FocusChanged "cmdPrevious", False
End Sub


' Met en évidence le bouton suivant quand son relais reçoit le focus clavier.
Private Sub peFocus_cmdNext_Enter()
    If Not mPE Is Nothing Then mPE.FocusChanged "cmdNext", True
End Sub

' Informe la présentation que le bouton suivant n'a plus le focus clavier.
Private Sub peFocus_cmdNext_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Not mPE Is Nothing Then mPE.FocusChanged "cmdNext", False
End Sub


' Reporte sur le bouton fermer l'arrivée du focus dans son relais clavier.
Private Sub peFocus_cmdClose_Enter()
    If Not mPE Is Nothing Then mPE.FocusChanged "cmdClose", True
End Sub

' Enlève la mise en évidence de focus du bouton fermer quand son relais est quitté.
Private Sub peFocus_cmdClose_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Not mPE Is Nothing Then mPE.FocusChanged "cmdClose", False
End Sub


' Signale le focus clavier de la commande d'effacement des acquittements à la présentation des boutons.
Private Sub peFocus_cmdClearAck_Enter()
    If Not mPE Is Nothing Then mPE.FocusChanged "cmdClearAck", True
End Sub

' Signale la perte du focus clavier de la commande d'effacement des acquittements.
Private Sub peFocus_cmdClearAck_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Not mPE Is Nothing Then mPE.FocusChanged "cmdClearAck", False
End Sub


' Actualise le focus visuel de la commande d'effacement de l'historique depuis son relais clavier.
Private Sub peFocus_cmdClearHistory_Enter()
    If Not mPE Is Nothing Then mPE.FocusChanged "cmdClearHistory", True
End Sub

' Retire le focus visuel de la commande d'effacement de l'historique lorsque son relais est quitté.
Private Sub peFocus_cmdClearHistory_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Not mPE Is Nothing Then mPE.FocusChanged "cmdClearHistory", False
End Sub


' Offre au code appelant le nettoyage explicite de la présentation et du badge du formulaire.
Public Sub PERelease()
    PEEnd
End Sub

' Restaure puis resynchronise la présentation des boutons et du badge sans recharger les messages.
Public Sub PERefresh()
    PEBegin
    PESync
End Sub


