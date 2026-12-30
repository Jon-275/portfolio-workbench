Attribute VB_Name = "EngineSocialSecurity"
Option Explicit

' Social Security for one person and one year: claim factors, the gross benefit and the earnings test, and the split
' of what a couple receives. The same functions as risk_engine.social_security, with the same order of arithmetic. No
' sheet, no file, no text: a kernel module.
'
' EngineFacts takes the gross benefit of each person and of a survivor from here, with the claim factor of an amount
' at full retirement age, the exempt amounts and what is withheld. EngineYear takes the primary's part for Missouri.
'
' Every law figure is an argument that the caller takes from the source blocks of the tax tables. months() is
' indexed by birth year, its last row for that year and later. numerators() is indexed by claim age, and holds
' factors times 3,600 for the last full retirement age of months(). An entry outside its domain is an internal
' fault: the caller refuses it by name before it comes here.

Public Const SOCIAL_FAULT As Long = 20735
' The claim factors are printed times this number, so that each is whole. The rates a month are 5/9 of 1% for the first
' 36 months before full retirement age, 5/12 of 1% beyond (20 CFR 404.410) and 2/3 of 1% after it (20 CFR 404.313):
' 20, 15 and 24 parts of 3,600.
Private Const FACTOR_SCALE As Long = 3600

' Stop with an internal fault that names the rule broken.
' Rule: a value outside a procedure's domain ends the run with a named fault, never a wrong answer.
' Source: record:vba-port-rules
Private Sub Fault(ByVal reason As String)
    Err.Raise SOCIAL_FAULT, "EngineSocialSecurity", reason
End Sub

' The full retirement age in months. Later births than the table's last year have that year's age.
' Rule: full retirement age follows the birth year.
' Source: law:ss.full_retirement_months
' Python: risk_engine.social_security:full_retirement_months
Public Function EngineSocialSecurity_FullRetirementMonths(ByVal birthYear As Long, ByRef months() As Double) As Double
    If birthYear < LBound(months) Then Fault "The table of full retirement ages starts with later births."
    If birthYear > UBound(months) Then
        EngineSocialSecurity_FullRetirementMonths = months(UBound(months))
    Else
        EngineSocialSecurity_FullRetirementMonths = months(birthYear)
    End If
End Function

' The claim factor times 3,600 for a person whose full retirement age is ownMonths. A person who reaches it some
' months before the table's age is that much later on it, so the figure lies that many months on from the claim age:
' along the year that follows it, and along the last year for the last age.
' Rule: a claim before full retirement age is reduced for each month and a later one raised for each month.
' Source: law:ss.early.first_rate, law:ss.early.further_rate, law:ss.delayed.rate
' Python: risk_engine.social_security:claim_numerator
Public Function EngineSocialSecurity_ClaimNumerator(ByVal claimAge As Long, ByVal ownMonths As Double, _
                                                    ByVal tableMonths As Double, ByRef numerators() As Double) As Double
    Dim start As Long
    Dim stepUp As Double
    If claimAge < LBound(numerators) Or claimAge > UBound(numerators) Then Fault "No claim factor for this age."
    If tableMonths - ownMonths < 0 Or tableMonths - ownMonths > 12 Then Fault "No claim factor for this full retirement age."
    start = claimAge
    If claimAge = UBound(numerators) Then start = claimAge - 1
    stepUp = (numerators(start + 1) - numerators(start)) / 12
    EngineSocialSecurity_ClaimNumerator = numerators(claimAge) + (tableMonths - ownMonths) * stepUp
End Function

' The yearly benefit at the claim age, in opening-year dollars. Basis 1: quoted at the claim age. Basis 2: quoted at
' full retirement age, so the claim factor applies. An amount above zero needs one of the two. A blank basis is 0.
' Rule: a benefit quoted at full retirement age is multiplied by the claim factor, one quoted at the claim age is not.
' Source: law:ss.early.first_rate, law:ss.delayed.rate
' Python: risk_engine.social_security:claim_amount
Public Function EngineSocialSecurity_ClaimAmount(ByVal amount As Double, ByVal basis As Long, _
                                                 ByVal numerator As Double) As Double
    If amount = 0 Or basis = 1 Then
        EngineSocialSecurity_ClaimAmount = amount
        Exit Function
    End If
    If basis <> 2 Then Fault "A benefit needs a basis of 1 or 2."
    EngineSocialSecurity_ClaimAmount = amount * (numerator / FACTOR_SCALE)
End Function

' A year's benefit before the earnings test: the amount at the claim age times this person's own index.
' Rule: each person's benefit rises with prices from that person's own claim year.
' Source: record:parity-contract
' Python: risk_engine.social_security:gross
Public Function EngineSocialSecurity_Gross(ByVal amount As Double, ByVal basis As Long, ByVal numerator As Double, _
                                           ByVal index As Double) As Double
    EngineSocialSecurity_Gross = EngineSocialSecurity_ClaimAmount(amount, basis, numerator) * index
End Function

' The survivor's benefit: the share of both claim amounts together, times the survivor's index.
' Rule: in a survivor year the entered share of the couple's benefits is paid, and the other benefit ends.
' Source: record:parity-contract
' Python: risk_engine.social_security:survivor_gross
Public Function EngineSocialSecurity_SurvivorGross(ByVal share As Double, ByVal primary As Double, ByVal spouse As Double, _
                                                   ByVal index As Double) As Double
    EngineSocialSecurity_SurvivorGross = share * (primary + spouse) * index
End Function

' A monthly exempt amount: indexed, rounded to the nearest step with a tie up, and never below last year's.
' Rule: the exempt amounts are indexed, rounded to the nearest 10 dollars, and never fall.
' Source: law:ss.earnings_test.monthly_exempt, law:ss.earnings_test.exempt_rounding
' Python: risk_engine.social_security:monthly_exempt
Public Function EngineSocialSecurity_MonthlyExempt(ByVal baseAmount As Double, ByVal index As Double, ByVal baseIndex As Double, _
                                                   ByVal stepUp As Double, ByVal previous As Double) As Double
    Dim raised As Double
    raised = stepUp * Int(baseAmount * index / baseIndex / stepUp + 0.5)
    If raised > previous Then
        EngineSocialSecurity_MonthlyExempt = raised
    Else
        EngineSocialSecurity_MonthlyExempt = previous
    End If
End Function

' Whether the earnings test applies this year. In the year of full retirement age it then needs a birth month.
' Rule: wages count from the claim to the year of full retirement age, and not for a claim at that age or later.
' Source: law:ss.earnings_test.monthly_exempt, law:ss.full_retirement_months
' Python: risk_engine.social_security:tested
Public Function EngineSocialSecurity_Tested(ByVal gross As Double, ByVal wages As Double, ByVal age As Long, _
                                            ByVal claimAge As Long, ByVal retirementAge As Long) As Boolean
    EngineSocialSecurity_Tested = (gross > 0 And wages > 0 And claimAge <= age And age <= retirementAge _
                                   And claimAge < retirementAge)
End Function

' The benefit withheld for one person's own wages, with yearly exempt amounts (twelve times the monthly ones). In the
' year of full retirement age only the months before the birth month count, for wages and benefit alike.
' Rule: one dollar is withheld for each two or three above the exempt amount, and never more than the benefit.
' Source: law:ss.earnings_test.dollars_per_dollar, law:ss.earnings_test.monthly_exempt
' Python: risk_engine.social_security:withheld
Public Function EngineSocialSecurity_Withheld(ByVal gross As Double, ByVal wages As Double, ByVal age As Long, _
                                              ByVal claimAge As Long, ByVal retirementAge As Long, _
                                              ByVal birthMonth As Long, ByVal exemptBefore As Double, _
                                              ByVal exemptDuring As Double, ByVal dollarsBefore As Double, _
                                              ByVal dollarsDuring As Double) As Double
    Dim monthsBefore As Double
    EngineSocialSecurity_Withheld = 0
    If Not EngineSocialSecurity_Tested(gross, wages, age, claimAge, retirementAge) Then Exit Function
    If age < retirementAge Then
        EngineSocialSecurity_Withheld = SmallerOf(gross, ExcessEarnings(wages, exemptBefore, dollarsBefore))
        Exit Function
    End If
    If birthMonth < 1 Or birthMonth > 12 Then Fault "The earnings test needs a birth month from 1 to 12."
    monthsBefore = birthMonth - 1
    EngineSocialSecurity_Withheld = SmallerOf(gross * monthsBefore / 12, _
                                              ExcessEarnings(wages * monthsBefore / 12, exemptDuring, dollarsDuring))
End Function

' The benefit paid: the gross benefit less what is withheld.
' Rule: cash, tax and income tests use the benefit received.
' Source: law:ss.earnings_test.dollars_per_dollar
' Python: risk_engine.social_security:received
Public Function EngineSocialSecurity_Received(ByVal gross As Double, ByVal taken As Double) As Double
    EngineSocialSecurity_Received = gross - taken
End Function

' The primary's part, from 0 to 1, of the benefits a couple receives. The spouse has the rest.
' Rule: taxable benefits are split between spouses by what each receives; one who receives all has exactly 1.
' Source: record:the-year-opening-in-vba
' Python: risk_engine.social_security:primary_share
Public Function EngineSocialSecurity_PrimaryShare(ByVal primary As Double, ByVal spouse As Double) As Double
    EngineSocialSecurity_PrimaryShare = 0
    If primary + spouse <> 0 Then EngineSocialSecurity_PrimaryShare = primary / (primary + spouse)
End Function

' The excess earnings: the wages above the exempt amount over the rate, rounded down to a whole dollar.
' Rule: excess earnings are rounded down to a whole dollar.
' Source: law:ss.earnings_test.dollars_per_dollar
' Python: risk_engine.social_security:_excess
Private Function ExcessEarnings(ByVal wages As Double, ByVal exempt As Double, ByVal perDollar As Double) As Double
    ExcessEarnings = 0
    If wages > exempt Then ExcessEarnings = Int((wages - exempt) / perDollar)
End Function

' The smaller of two amounts; the first on a tie, as Python's min.
' Rule: Python's min returns the first argument on a tie; the port does the same (port rule 13).
' Source: record:vba-port-rules
Private Function SmallerOf(ByVal first As Double, ByVal other As Double) As Double
    SmallerOf = first
    If other < first Then SmallerOf = other
End Function
