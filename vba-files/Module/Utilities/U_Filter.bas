'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Evaluates text, numeric, And date criteria used by array filters.
' ==============================================================================

Option Explicit

Public Enum FilterMatchMode
MatchAll = 0
MatchAny = 1
End Enum

' ==============================================================================
' DESCRIPTION: Compares a value With a criterion And Optional comparison operator.
' INPUTS:      cellValue (Variant) - Value To evaluate.
'              criteriaStr (String) - Criterion, optionally prefixed by an operator.
' RETURNS:     Boolean - True when the value satisfies the criterion.
' ==============================================================================
Public Function EvaluateCriteria(Byval cellValue As Variant, Byval criteriaStr As String) As Boolean
    If IsError(cellValue) Or IsNull(cellValue) Then Exit Function

    criteriaStr = Trim(criteriaStr)

    ' Handle a True blank criteria string
    If criteriaStr = "" Then
    EvaluateCriteria = (Trim(CStr(cellValue)) = "")
    Exit Function
    End If

    Dim op As String: op = "="
    Dim opLen As Long: opLen = 0   ' Track actual characters To strip

    ' 1. Identify the operator And how many characters To remove
    If Left(criteriaStr, 2) = "==" Then
    op = "="
    opLen = 1                  ' Strip only the first "=", preserving the second
    Elseif Left(criteriaStr, 2) = ">=" Then
    op = ">=": opLen = 2
    Elseif Left(criteriaStr, 2) = "<=" Then
    op = "<=": opLen = 2
    Elseif Left(criteriaStr, 2) = "<>" Or Left(criteriaStr, 2) = "!=" Then
    op = "<>": opLen = 2
    Elseif Left(criteriaStr, 1) = ">" Then
    op = ">": opLen = 1
    Elseif Left(criteriaStr, 1) = "<" Then
    op = "<": opLen = 1
    Elseif Left(criteriaStr, 1) = "=" Then
    op = "=": opLen = 1
    End If

    ' 2. Dynamically shave off only the detected operator prefix
    Dim cleanCriteria As String
    cleanCriteria = Trim(Mid(criteriaStr, opLen + 1))

    ' 3. Type Casting Strategy (Safe Date -> Numeric -> String)
    Dim isCritDate As Boolean, isCellDate As Boolean
    Dim dCrit As Date, dVal As Date

    ' Error-protected check To see If BOTH items can be evaluated As dates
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
    On Error Goto 0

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
    Elseif IsNumeric(cleanCriteria) And IsNumeric(cellValue) And Not IsEmpty(cellValue) Then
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
