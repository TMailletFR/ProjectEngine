VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsPerfScope"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Nom et mission : clsPerfScope termine automatiquement une mesure de performance quand l'objet de mesure est libéré.
' Responsabilité : conserve le jeton d'une mesure ouverte et le remet au profileur lors de sa terminaison.
' Entrées : jeton attribué par le service de profilage.
' Sorties : appel à Profiler_EndScope pour le jeton non nul détenu.
' Interactions : les procédures gardent cet objet pendant la phase mesurée ; mod_PerfProfiler centralise les mesures.
' Limites : ne choisit pas les phases ni leur durée et ne possède aucune logique de planning ; la fin dépend de la libération effective de l'objet.


'===============================================================================
' DOMAINE / DOMAIN : Performance / Profiler
'
' FR
' Encapsule l'etat et le contrat Perf Scope sans exposer ses structures mutables.
' Ne porte aucune orchestration de workflow.
'
' EN
' Encapsulates Perf Scope state and contract without exposing mutable internals.
' Owns no workflow orchestration.
'
' CONTRATS / CONTRACTS : Init
' CALLBACKS EXTERNES / EXTERNAL CALLBACKS : Class_Terminate
'===============================================================================


Private mToken As Long

' Associe à l'objet le jeton de la mesure de performance à clôturer.
Public Sub Init(ByVal token As Long)
    mToken = token
End Sub

' Clôt la mesure encore associée à l'objet lors de sa libération puis efface le jeton.
Private Sub Class_Terminate()
    If mToken <> 0 Then Profiler_EndScope mToken
    mToken = 0
End Sub
