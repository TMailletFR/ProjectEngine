Attribute VB_Name = "mod_ExcelCompatibility"
Option Explicit

' Nom et mission : mod_ExcelCompatibility centralise la détection de prise en charge des commentaires modernes avec fil de discussion dans Excel.
' Responsabilité : sonder une fois la propriété CommentThreaded, conserver le résultat en mémoire et proposer une substitution explicite pour les tests.
' Entrées : accès à la cellule A1 de la première feuille et éventuelle valeur de compatibilité imposée par un test.
' Sorties : compatibilité booléenne et état technique comprenant l'erreur observée lors du sondage.
' Interactions : les aides WBS et la présentation finance utilisent cette réponse pour adapter leur gestion des commentaires.
' Limites : teste l'accès à une propriété sans créer de commentaire ; une erreur d'accès est classée comme non prise en charge. La substitution de test ne décrit pas les capacités réelles d'Excel.


' Central, in-memory probes for Excel API capabilities that vary by Office build.

Private Const EXCEL_COMPAT_UNKNOWN As Long = 0
Private Const EXCEL_COMPAT_SUPPORTED As Long = 1
Private Const EXCEL_COMPAT_UNSUPPORTED As Long = 2

Private gThreadedCommentsProbeState As Long
Private gThreadedCommentsOverrideState As Long
Private gThreadedCommentsProbeErrorNumber As Long
Private gThreadedCommentsProbeErrorDescription As String


' Teste une seule fois l'accès à CommentThreaded et mémorise son succès ou son erreur, sauf si un test impose explicitement le résultat.
Public Function ExcelCompatibility_SupportsThreadedComments() As Boolean
    Dim probeCell As Range
    Dim threadedComment As Object
    Dim errorNumber As Long
    Dim errorDescription As String

    If gThreadedCommentsOverrideState <> EXCEL_COMPAT_UNKNOWN Then
        ExcelCompatibility_SupportsThreadedComments = _
            (gThreadedCommentsOverrideState = EXCEL_COMPAT_SUPPORTED)
        Exit Function
    End If

    If gThreadedCommentsProbeState = EXCEL_COMPAT_UNKNOWN Then
        On Error Resume Next
        Set probeCell = ThisWorkbook.Worksheets(1).Range("A1")
        Set threadedComment = probeCell.CommentThreaded
        errorNumber = Err.Number
        errorDescription = Err.Description
        On Error GoTo 0

        gThreadedCommentsProbeErrorNumber = errorNumber
        gThreadedCommentsProbeErrorDescription = errorDescription
        If errorNumber = 0 Then
            gThreadedCommentsProbeState = EXCEL_COMPAT_SUPPORTED
        Else
            gThreadedCommentsProbeState = EXCEL_COMPAT_UNSUPPORTED
        End If
    End If

    ExcelCompatibility_SupportsThreadedComments = _
        (gThreadedCommentsProbeState = EXCEL_COMPAT_SUPPORTED)
End Function


' Décrit l'état du sondage, la substitution éventuelle et l'erreur mémorisée, sans déclencher un nouveau sondage.
Public Function ExcelCompatibility_ThreadedCommentsProbeStatus() As String
    Dim stateText As String

    Select Case gThreadedCommentsProbeState
        Case EXCEL_COMPAT_SUPPORTED
            stateText = "SUPPORTED"
        Case EXCEL_COMPAT_UNSUPPORTED
            stateText = "UNSUPPORTED"
        Case Else
            stateText = "UNKNOWN"
    End Select

    If gThreadedCommentsOverrideState = EXCEL_COMPAT_SUPPORTED Then
        stateText = "OVERRIDE_SUPPORTED"
    ElseIf gThreadedCommentsOverrideState = EXCEL_COMPAT_UNSUPPORTED Then
        stateText = "OVERRIDE_UNSUPPORTED"
    End If

    ExcelCompatibility_ThreadedCommentsProbeStatus = _
        stateText & ";error=" & CStr(gThreadedCommentsProbeErrorNumber) & _
        ";description=" & gThreadedCommentsProbeErrorDescription
End Function


' Impose explicitement une réponse de compatibilité pour exercer les branches de test, sans sonder ni modifier l'installation Excel.
Public Sub ExcelCompatibility_TestSetThreadedCommentsSupported(ByVal supported As Boolean)
    If supported Then
        gThreadedCommentsOverrideState = EXCEL_COMPAT_SUPPORTED
    Else
        gThreadedCommentsOverrideState = EXCEL_COMPAT_UNSUPPORTED
    End If
End Sub


' Retire la substitution de test et efface le sondage mémorisé pour que le prochain appel interroge de nouveau Excel.
Public Sub ExcelCompatibility_TestClearThreadedCommentsOverride()
    gThreadedCommentsOverrideState = EXCEL_COMPAT_UNKNOWN
    gThreadedCommentsProbeState = EXCEL_COMPAT_UNKNOWN
    gThreadedCommentsProbeErrorNumber = 0
    gThreadedCommentsProbeErrorDescription = vbNullString
End Sub
