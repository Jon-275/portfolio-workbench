Attribute VB_Name = "EngineState"
Option Explicit

' The year's state income tax. In this unit (K-4b) only the states with no income tax are
' ported: their tax, payroll and lines are zero. A year of a state that charges income tax is
' refused with QS_NOT_PORTED until K-4c and K-4d port it. Python:
' tools/risk_engine/state_schedules.py (price_state, state_local) for NoStateIncomeTax.
'
' Invariants: the plain tax is a function of the measures and the year's facts only; a
' refusal sets the first reason Python raises (EngineSchedule_Refuse keeps the first) and
' computes on, so no division or error follows from it.

Private mScheduleCount As Long

' Remember how many state schedules the year loaded; they are schedules 1 to total.
Public Sub EngineState_Bind(ByVal total As Long)
    mScheduleCount = total
End Sub

' The employee state payroll charge: none in a state with no income tax.
' Python: quote_local._state_payroll.
Public Function EngineState_PayrollCharge() As Double
    EngineState_PayrollCharge = 0
End Function

' Price one request's state income tax and payroll at one point. Python: state_schedules.price_state.
' A state that charges income tax is not ported in this unit and is refused.
Public Sub EngineState_PricePoint(ByVal agi As Double, ByVal taxableSs As Double, ByVal traditional As Double, _
                                  ByVal conversion As Double, ByVal realized As Double, ByVal capital As Double, _
                                  ByVal eligible As Double, ByVal share As Double)
    If EngineQuote_StateKind() <> STATE_NONE Then EngineSchedule_Refuse QS_NOT_PORTED
End Sub

' The state income tax of the last point. Python: StateQuoteResult.income_tax.
Public Function EngineState_IncomeTax() As Double
    EngineState_IncomeTax = 0
End Function

' The state payroll of the last point. Python: StateQuoteResult.payroll.
Public Function EngineState_Payroll() As Double
    EngineState_Payroll = 0
End Function

' The state AGI of the last point. Python: StateQuoteResult.state_agi.
Public Function EngineState_Agi() As Double
    EngineState_Agi = 0
End Function

' The state taxable income of the last point. Python: StateQuoteResult.taxable.
Public Function EngineState_Taxable() As Double
    EngineState_Taxable = 0
End Function

' The exemption credit of the last point. Python: StateQuoteResult.exemption_credit.
Public Function EngineState_Credit() As Double
    EngineState_Credit = 0
End Function

' California's capital income of the last point, zero elsewhere. Python: StateQuoteResult.capital_income.
Public Function EngineState_Capital() As Double
    EngineState_Capital = 0
End Function

' California's closing loss carry of the last point, zero elsewhere. Python: price_state with detail.
Public Function EngineState_ClosingLoss(ByVal realized As Double) As Double
    EngineState_ClosingLoss = 0
End Function

' Hand over the local measures the federal steps filled. Python: the measures quote_local passes to state_local.
Public Sub EngineState_Measures(ByVal agi As Long, ByVal taxableSs As Long, ByVal traditional As Long, _
                                ByVal conversion As Long, ByVal realized As Long, ByVal capital As Long, _
                                ByVal eligible As Long, ByVal share As Long)
End Sub

' The state income tax near the position as a slot: zero in a state with no income tax.
' Python: state_schedules.state_local.
Public Function EngineState_Local() As Long
    If EngineQuote_StateKind() <> STATE_NONE Then EngineSchedule_Refuse QS_NOT_PORTED
    EngineState_Local = LConst(0)
End Function
