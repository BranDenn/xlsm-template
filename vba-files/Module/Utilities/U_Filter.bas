'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Evaluates text, numeric, and date criteria used by array filters.
' ==============================================================================

Option Explicit

Public Enum FilterMatchMode
    MatchAll = 0
    MatchAny = 1
End Enum

' ==============================================================================
' DESCRIPTION: Compares a value with a criterion and optional comparison operator.
' INPUTS:      cellValue (Variant) - Value to evaluate.
'              criteriaStr (String) - Criterion, optionally prefixed by an operator.
' RETURNS:     Boolean - True when the value satisfies the criterion.
'==============================================================================
Public Function EvaluateCriteria(ByVal cellValue As Variant, ByVal criteriaStr As String) As Boolean
    If IsError(cellValue) Or IsNull(cellValue) Then Exit Function

    criteriaStr = Trim(criteriaStr)
    
    ' Handle a true blank criteria string
    If criteriaStr = "" Then
        EvaluateCriteria = (Trim(CStr(cellValue)) = "")
        Exit Function
    End If
    
    Dim op As String: op = "="
    Dim opLen As Long: opLen = 0   ' Track actual characters to strip
    
    ' 1. Identify the operator and how many characters to remove
    If Left(criteriaStr, 2) = "==" Then
        op = "="
        opLen = 1                  ' Strip only the first "=", preserving the second
    ElseIf Left(criteriaStr, 2) = ">=" Then
        op = ">=": opLen = 2
    ElseIf Left(criteriaStr, 2) = "<=" Then
        op = "<=": opLen = 2
    ElseIf Left(criteriaStr, 2) = "<>" Or Left(criteriaStr, 2) = "!=" Then
        op = "<>": opLen = 2
    ElseIf Left(criteriaStr, 1) = ">" Then
        op = ">": opLen = 1
    ElseIf Left(criteriaStr, 1) = "<" Then
        op = "<": opLen = 1
    ElseIf Left(criteriaStr, 1) = "=" Then
        op = "=": opLen = 1
    End If
    
    ' 2. Dynamically shave off only the detected operator prefix
    Dim cleanCriteria As String
    cleanCriteria = Trim(Mid(criteriaStr, opLen + 1))
    
    ' 3. Type Casting Strategy (Safe Date -> Numeric -> String)
    Dim isCritDate As Boolean, isCellDate As Boolean
    Dim dCrit As Date, dVal As Date
    
    ' Error-protected check to see if BOTH items can be evaluated as dates
    On Error Resume Next
    isCritDate = IsDate(cleanCriteria)
    If isCritDate Then dCrit = DateValue(cleanCriteria)
    
    isCellDate = IsDate(cellValue)
    If isCellDate Then dVal = DateValue(cellValue)
    
    ' Reset error handling immediately
    If Err.Number <> 0 Then
        isCellDate = False
        Err.Clear
    End If
    On Error GoTo 0
    
    ' Execute Comparison
    If isCritDate And isCellDate Then
        Select Case op
            Case "=":  EvaluateCriteria = (dVal = dCrit)
            Case ">":  EvaluateCriteria = (dVal > dCrit)
            Case "<":  EvaluateCriteria = (dVal < dCrit)
            Case ">=": EvaluateCriteria = (dVal >= dCrit)
            Case "<=": EvaluateCriteria = (dVal <= dCrit)
            Case "<>": EvaluateCriteria = (dVal <> dCrit)
        End Select
    ElseIf IsNumeric(cleanCriteria) And IsNumeric(cellValue) And Not IsEmpty(cellValue) Then
        Dim nVal As Double: nVal = CDbl(cellValue)
        Dim nCrit As Double: nCrit = CDbl(cleanCriteria)
        Select Case op
            Case "=":  EvaluateCriteria = (nVal = nCrit)
            Case ">":  EvaluateCriteria = (nVal > nCrit)
            Case "<":  EvaluateCriteria = (nVal < nCrit)
            Case ">=": EvaluateCriteria = (nVal >= nCrit)
            Case "<=": EvaluateCriteria = (nVal <= nCrit)
            Case "<>": EvaluateCriteria = (nVal <> nCrit)
        End Select
    Else
        ' Fallback text comparison (Case Insensitive)
        Dim sVal As String: sVal = UCase(Trim(CStr(cellValue)))
        Dim sCrit As String: sCrit = UCase(cleanCriteria)
        Select Case op
            Case "=":  EvaluateCriteria = (sVal = sCrit)
            Case ">":  EvaluateCriteria = (sVal > sCrit)
            Case "<":  EvaluateCriteria = (sVal < sCrit)
            Case ">=": EvaluateCriteria = (sVal >= sCrit)
            Case "<=": EvaluateCriteria = (sVal <= sCrit)
            Case "<>": EvaluateCriteria = (sVal <> sCrit)
        End Select
    End If
End Function