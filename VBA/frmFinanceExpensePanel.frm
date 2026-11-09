VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmFinanceExpensePanel 
   Caption         =   "UserForm1"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "frmFinanceExpensePanel.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmFinanceExpensePanel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Nom et mission : frmFinanceExpensePanel accompagne la saisie des dépenses sur une feuille temporaire avec des commandes de confirmation et d'annulation.
' Responsabilité : il affiche le contexte du projet et relaie les gestes de l'utilisateur vers la session financière qui possède le brouillon.
' Entrées : noms du projet et de la feuille de saisie, clics sur les commandes et demande de fermeture.
' Sorties : demandes de confirmation ou d'annulation et états visuels des boutons ; aucune dépense n'est conservée dans ce panneau.
' Interactions : Finance_ExpenseSheetAction et Finance_ExpenseSheetCancel gèrent validation, stockage et nettoyage ; FinanceUI prépare le formulaire et présente les erreurs.
' Limites : le panneau ne valide pas les montants, ne recalcule pas les finances et ne supprime pas lui-même la feuille de brouillon.

Private mPE As PEConsolePresentation
Private WithEvents mDefault As MSForms.CommandButton
Attribute mDefault.VB_VarHelpID = -1
Private WithEvents mCancel As MSForms.CommandButton
Attribute mCancel.VB_VarHelpID = -1


' Construit le panneau avec le nom du projet, la feuille à remplir et les commandes de confirmation ou d'annulation.
Public Sub Prepare(ByVal projectName As String, ByVal sheetName As String)
    FinanceUI_Init Me, Finance_Text("EXPENSES") & " | " & projectName, 400, 160
    FinanceUI_Label Me, "message", Replace$(Finance_Text("NATIVE_PANEL"), "{Sheet}", sheetName), 18, 14, 360, 66
    FinanceUI_Button Me, "confirm", Finance_Text("CONFIRM"), 48, 96, 145
    FinanceUI_Button Me, "cancel", Finance_Text("CANCEL"), 205, 96, 165, True
    Set mPE = FinanceUI_Buttons(Me, Array("confirm", "cancel"), mDefault, mCancel)
End Sub

' Relaye la commande choisie au service de saisie financière et présente toute erreur avec le traitement commun FinanceUI.
Public Sub PEInvoke(ByVal name As String)
    On Error GoTo Failed
    Finance_ExpenseSheetAction name
    Exit Sub
Failed: FinanceUI_Error
End Sub

' Transmet la confirmation par défaut au gestionnaire commun des boutons.
Private Sub mDefault_Click()
    mPE.InvokeDefault
End Sub

' Transmet l'annulation au gestionnaire commun pour utiliser le même traitement que le bouton visible.
Private Sub mCancel_Click()
    mPE.InvokeCancel
End Sub

' Demande au gestionnaire de présentation de mettre en évidence le bouton survolé.
Public Sub PEHover(ByVal name As String)
    If Not mPE Is Nothing Then mPE.Hover name
End Sub

' Efface la mise en évidence des boutons lorsque le pointeur revient sur le fond du panneau.
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    PEHover ""
End Sub

' Transforme la fermeture par la croix en annulation de la session de saisie sans déchargement récursif ; lors d'un déchargement, détache les liaisons de boutons.
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    On Error GoTo Failed
    If CloseMode = 0 Then
        Cancel = True: Finance_ExpenseSheetCancel False
    Else
        If Not mPE Is Nothing Then mPE.Detach
        Set mPE = Nothing
    End If
    Exit Sub
Failed: FinanceUI_Error
End Sub

' Libère la référence de présentation lorsque le panneau est détruit.
Private Sub UserForm_Terminate()
    Set mPE = Nothing
End Sub

