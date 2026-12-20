Attribute VB_Name = "EngineLedger"
Option Explicit

' Rule: each priced year keeps the policy its quote used. The first policy row is the first plan year.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.ledger_view:_policy_row
Public Sub EngineLedger_PolicyRow(ByVal k As Long, ByRef grid() As Double)
    Dim j As Long
    Dim federalBase As Long
    Dim caBase As Long
    If EngineStatePolicy_Status(k) <> PS_PRICED Then
        Err.Raise ENGINE_ERROR, "EngineLedger", "No priced state policy for this year."
    End If
    grid(k, YEAR_POLICY_YEAR) = EngineFacts_Year(k, FACT_YEAR)
    For j = 1 To POLICY_TOTAL
        grid(k, YEAR_POLICY_FEDERAL_DEDUCTION + j - 1) = EnginePolicy_Value(k, j)
    Next j
    For j = 1 To SPV_TOTAL
        grid(k, YEAR_POLICY_ORDINARY_RATE_1 + j - 1) = EngineStatePolicy_Value(k, j)
    Next j
    federalBase = EnginePolicy_BaseYear(k)
    For j = YEAR_POLICY_FEDERAL_DEDUCTION_BASE_YEAR To YEAR_POLICY_GAINS_FLOORS_BASE_YEAR
        grid(k, j) = federalBase
    Next j
    If grid(k, YEAR_POLICY_STATE_KIND) = SK_CALIFORNIA Then
        caBase = EngineStatePolicy_CaBase(k)
        For j = YEAR_POLICY_CA_DEDUCTION_BASE_YEAR To YEAR_POLICY_CA_CREDIT_THRESHOLD_BASE_YEAR
            grid(k, j) = caBase
        Next j
    End If
End Sub
