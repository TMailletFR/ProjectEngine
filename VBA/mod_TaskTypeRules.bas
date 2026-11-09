Attribute VB_Name = "mod_TaskTypeRules"
Option Explicit

' Nom et mission : mod_TaskTypeRules fournit une reconnaissance commune des jalons et activités de type effort continu, dites LOE.
' Responsabilité : il normalise uniquement la syntaxe nécessaire à ces comparaisons et applique la même reconnaissance aux valeurs seules ou aux lignes de tableaux.
' Entrées : valeur de type de tâche ou tableau en mémoire avec sa correspondance de colonnes et sa ligne.
' Sorties : indicateurs jalon ou LOE, sans modification de la valeur source.
' Interactions : calcul, compilation du réseau, analyses et rendu peuvent partager ces classifications plutôt que définir chacun leurs propres variantes.
' Limites : il ne valide pas toute la saisie des types, ne choisit pas les tâches à exclure d'un calcul et ne lit ni feuille ni forme graphique.


' Reconnaît les désignations Milestone, MS et Jalon après normalisation de leur syntaxe.
Public Function TaskTypeRules_IsMilestoneValue(ByVal rawValue As Variant) As Boolean

    Dim normalizedValue As String

    normalizedValue = TaskTypeRules_NormalizeComparisonValue(rawValue)

    TaskTypeRules_IsMilestoneValue = _
        (normalizedValue = "MILESTONE") Or _
        (normalizedValue = "MS") Or _
        (normalizedValue = "JALON")

End Function

' Reconnaît LOE, Level of Effort et Level of Effort Task avec leurs variantes de séparateurs et de casse.
Public Function TaskTypeRules_IsLevelOfEffortValue(ByVal rawValue As Variant) As Boolean

    Dim normalizedValue As String

    normalizedValue = TaskTypeRules_NormalizeComparisonValue(rawValue)

    TaskTypeRules_IsLevelOfEffortValue = _
        (normalizedValue = "LOE") Or _
        (normalizedValue = "LEVEL OF EFFORT") Or _
        (normalizedValue = "LEVEL OF EFFORT TASK")

End Function

' Applique la reconnaissance de jalon au champ de type d'une ligne en mémoire ; rend faux si la ligne ou la colonne n'est pas exploitable.
Public Function TaskTypeRules_IsMilestoneRow( _
    ByRef dataArr As Variant, _
    ByVal columnMap As Object, _
    ByVal dataRow As Long, _
    Optional ByVal taskTypeColumnKey As String = "Task Type") As Boolean

    On Error GoTo SafeExit

    If columnMap Is Nothing Then Exit Function
    If Not columnMap.Exists(taskTypeColumnKey) Then Exit Function
    If dataRow < LBound(dataArr, 1) Then Exit Function
    If dataRow > UBound(dataArr, 1) Then Exit Function

    TaskTypeRules_IsMilestoneRow = _
        TaskTypeRules_IsMilestoneValue(dataArr(dataRow, columnMap(taskTypeColumnKey)))

SafeExit:
End Function

' Applique la règle commune de reconnaissance LOE à une ligne du tableau et rend faux lorsque les références de lecture sont invalides.
Public Function TaskTypeRules_IsLevelOfEffortRow( _
    ByRef dataArr As Variant, _
    ByVal columnMap As Object, _
    ByVal dataRow As Long, _
    Optional ByVal taskTypeColumnKey As String = "Task Type") As Boolean

    On Error GoTo SafeExit

    If columnMap Is Nothing Then Exit Function
    If Not columnMap.Exists(taskTypeColumnKey) Then Exit Function
    If dataRow < LBound(dataArr, 1) Then Exit Function
    If dataRow > UBound(dataArr, 1) Then Exit Function

    TaskTypeRules_IsLevelOfEffortRow = _
        TaskTypeRules_IsLevelOfEffortValue(dataArr(dataRow, columnMap(taskTypeColumnKey)))

SafeExit:
End Function

' Uniformise majuscules, espaces, tirets et traits de soulignement pour comparer les types, sans réécrire la saisie d'origine.
Private Function TaskTypeRules_NormalizeComparisonValue(ByVal rawValue As Variant) As String

    Dim normalizedValue As String

    normalizedValue = UCase$(Trim$(CStr(rawValue)))
    normalizedValue = Replace$(normalizedValue, "-", " ")
    normalizedValue = Replace$(normalizedValue, "_", " ")

    Do While InStr(1, normalizedValue, "  ", vbBinaryCompare) > 0
        normalizedValue = Replace$(normalizedValue, "  ", " ")
    Loop

    TaskTypeRules_NormalizeComparisonValue = normalizedValue

End Function
