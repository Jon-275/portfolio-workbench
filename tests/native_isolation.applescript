-- Scoped test for two disposable files only. No save, activation or trust-policy changes.
-- Require both a blank value and an absent formula. AppleScript can report either as empty text.
on erasedCell(observedValue, observedFormula)
    repeat with witness in {observedValue, observedFormula}
        set actual to contents of witness
        if actual is not missing value then
            if class of actual is not text then return false
            if length of actual is not 0 then return false
        end if
    end repeat
    return true
end erasedCell

on requireProcess(expectedPID)
    if (do shell script "/usr/bin/pgrep -x 'Microsoft Excel'") is not expectedPID then error "Excel process changed."
end requireProcess

on requirePath(bookName, bookPath)
    set hfsPath to (POSIX file bookPath) as text
    tell application "Microsoft Excel"
        set actualPath to full name of workbook bookName
        considering case
            if actualPath is not bookPath and actualPath is not hfsPath then error "Unexpected workbook path."
        end considering
    end tell
end requirePath

on requirePair(pidText, planPath, controlPath)
    my requireProcess(pidText)
    tell application "Microsoft Excel"
        if (count workbooks) is not 2 then error "Session changed."
        my requirePath("isolation.xlsm", planPath)
        my requirePath("control.xlsx", controlPath)
        if (name of active workbook) is not "control.xlsx" or (name of active sheet) is not "Control" then error "Wrong active workbook or sheet."
    end tell
end requirePair

on settingsOfPlan()
    tell application "Microsoft Excel"
        set barText to status bar as text
        ignoring case
            if barText is "false" then set barText to "Excel default"
        end ignoring
        set observed to {calculation, calculate before save, enable events, screen updating, display alerts, display status bar, barText, enable cancel key, automation security, caption of active window}
        set planBook to workbook "isolation.xlsm"
        repeat with k from 1 to (count worksheets of planBook)
            set ws to worksheet k of planBook
            set end of observed to {name of ws, protect contents of ws, protect drawing objects of ws, protect scenarios of ws, protection mode of ws}
        end repeat
        return observed
    end tell
end settingsOfPlan

on restoreSession(pidText, planPath, controlPath, oldSettings)
    my requireProcess(pidText)
    tell application "Microsoft Excel"
        if oldSettings is not missing value then
            my requirePath("isolation.xlsm", planPath)
            if (count workbooks) > 1 then my requirePath("control.xlsx", controlPath)
            if (count workbooks) > 2 then error "Session changed during cleanup."
            if calculation is not calculation automatic then set calculation to calculation automatic
            if (calculate before save) is not (item 1 of oldSettings) then set calculate before save to item 1 of oldSettings
            if (enable events) is not (item 2 of oldSettings) then set enable events to item 2 of oldSettings
            if (screen updating) is not (item 3 of oldSettings) then set screen updating to item 3 of oldSettings
            if (display status bar) is not (item 4 of oldSettings) then set display status bar to item 4 of oldSettings
            if (enable cancel key) is not (item 5 of oldSettings) then set enable cancel key to item 5 of oldSettings
            if (display alerts) is not (item 7 of oldSettings) then set display alerts to item 7 of oldSettings
            if (status bar as text) is not ((item 8 of oldSettings) as text) then set status bar to item 8 of oldSettings
            if (automation security) is not (item 6 of oldSettings) then error "Automation security changed."
            if calculation is not calculation automatic then error "Calculation mode was not restored."
        end if
        repeat with itemPair in {{"control.xlsx", controlPath}, {"isolation.xlsm", planPath}}
            set bookName to item 1 of itemPair
            if exists workbook bookName then
                my requirePath(bookName, item 2 of itemPair)
                close workbook bookName saving no
            end if
        end repeat
        if (count workbooks) is not 0 then error "Session changed. Other workbooks left open."
    end tell
end restoreSession

on run argv
    set {pidText, planPath, planHash, controlPath, controlHash, endCell, stateCell, runMode} to argv
    if runMode is not in {"manual", "automatic"} then error "Unexpected test mode."
    repeat with filePair in {{planPath, planHash}, {controlPath, controlHash}}
        set hashLine to do shell script "/usr/bin/shasum -a 256 " & quoted form of (item 1 of filePair)
        if hashLine does not start with ((item 2 of filePair) & "  ") then error "Working copy changed."
    end repeat
    my requireProcess(pidText)
    set appPath to POSIX path of (path to application "Microsoft Excel")
    set observations to "build|" & appPath
    with timeout of 600 seconds
        tell application "Microsoft Excel"
            if (count workbooks) is not 0 then error "An empty Excel session is required."
            set priorSecurity to automation security
            set oldSettings to missing value
            set failureText to ""
            try
                open workbook workbook file name planPath update links do not update links read only false ignore read only recommended true add to mru false
                my requireProcess(pidText)
                if (count workbooks) is not 1 then error "Unexpected workbook on open."
                my requirePath("isolation.xlsm", planPath)
                if automation security is not priorSecurity then error "Automation security changed on open."
                if calculation is not calculation automatic then error "Expected Automatic after opening plan, observed " & (calculation as text)
                set oldSettings to {calculate before save, enable events, screen updating, display status bar, enable cancel key, priorSecurity, display alerts, status bar}
                open workbook workbook file name controlPath update links do not update links read only false ignore read only recommended true add to mru false
                my requirePair(pidText, planPath, controlPath)
                if automation security is not (item 6 of oldSettings) then error "Automation security changed."
                if calculation is not calculation automatic then error "Automatic mode changed on open."
                set controlSheet to worksheet "Control" of workbook "control.xlsx"
                set planBook to workbook "isolation.xlsm"
                set stateSheet to worksheet "Engine_State" of planBook
                set planCell to range endCell of worksheet "Plan Inputs" of planBook
                set locationCell to range stateCell of worksheet "Plan Inputs" of planBook
                if (value of locationCell) is not "TX" then error "Unexpected initial state."
                if (value of planCell) is not 95 then error "Unexpected plan horizon."
                set value of range "A1" of controlSheet to 10
                if (value of range "B1" of controlSheet) is not 11 then error "Control did not calculate."
                if runMode is "manual" then set calculation to calculation manual
                set originalWindow to caption of active window
                set firstContext to missing value
                set stepIndex to 0
                repeat with runSpec in {{0, 0}, {3, 0}, {5, 9}, {6, 3}, {0, 0}}
                    set stepIndex to stepIndex + 1
                    my requirePair(pidText, planPath, controlPath)
                    if stepIndex is 2 then
                        set value of planCell to 93
                        set value of locationCell to "FL"
                    end if
                    set value of range "A1" of controlSheet to (20 + stepIndex)
                    set controlBefore to value of range "B1" of controlSheet
                    if runMode is "manual" and controlBefore is not 11 then error "Manual sentinel was not dirty."
                    if runMode is "automatic" and controlBefore is not (21 + stepIndex) then error "Automatic sentinel did not calculate."
                    set previousState to my settingsOfPlan()
                    my requirePair(pidText, planPath, controlPath)
                    run VB macro "'isolation.xlsm'!EngineTest_Run" arg1 (item 1 of runSpec as integer) arg2 (item 2 of runSpec as integer)
                    my requirePair(pidText, planPath, controlPath)
                    set controlAfter to value of range "B1" of controlSheet
                    set outcomeText to (run VB macro "'isolation.xlsm'!EngineRunner_LastOutcome") as text
                    my requirePair(pidText, planPath, controlPath)
                    if (my settingsOfPlan()) is not previousState or (caption of active window) is not originalWindow then error "Excel settings, window or protection changed."
                    set baseStatus to value of range "B2" of stateSheet
                    set reportCount to value of range "Q2" of worksheet "Report_Data" of planBook
                    set observedState to value of range "B136" of worksheet "Inputs" of planBook
                    set trialState to value of range "B136" of worksheet "Trial_Inputs" of planBook
                    set marketState to value of range "BB710" of worksheet "Market_Paths" of planBook
                    set pathStatus to value of range "AL3" of worksheet "Market_Paths" of planBook
                    set riskStatus to value of range "Z1" of worksheet "Risk_Data" of planBook
                    set warningText to value of range "A44" of worksheet "Risk_Settings" of planBook
                    if warningText is missing value then set warningText to ""
                    set stateTrace to observedState & "|" & trialState & "|" & marketState & "|" & pathStatus & "|" & riskStatus & "|" & warningText
                    set observations to observations & linefeed & stepIndex & "|" & controlBefore & "|" & controlAfter & "|" & baseStatus & "|" & reportCount & "|" & stateTrace & "|" & outcomeText
                    if controlAfter is not controlBefore then error "The runner recalculated the other workbook."
                    set storedChunks to value of range "B14:G14" of stateSheet
                    if stepIndex is 1 then set firstContext to storedChunks
                    if stepIndex is 2 or stepIndex is 3 then
                        if storedChunks is not firstContext then error "The prior context changed."
                    end if
                    if stepIndex is in {1, 2, 3} then
                        if (value of range "C65" of worksheet "Projection" of planBook) is not 95 then error "Lost the prior projection."
                    end if
                    if stepIndex is 5 then
                        if storedChunks is firstContext then error "The new context was not published."
                        repeat with obsolete in {"C64", "C65"}
                            set priorCell to range (contents of obsolete) of worksheet "Projection" of planBook
                            set priorValue to value of priorCell
                            set priorFormula to formula of priorCell
                            if not my erasedCell(priorValue, priorFormula) then error "Obsolete year at " & obsolete & " (" & (priorValue as text) & ", " & (priorFormula as text) & ")."
                        end repeat
                        if (value of range "C63" of worksheet "Projection" of planBook) is not 93 then error "Retry did not shorten the projection."
                    end if
                end repeat
                if runMode is "manual" then
                    my requirePair(pidText, planPath, controlPath)
                    set calculation to calculation automatic
                    if (value of range "B1" of controlSheet) is not 26 then error "Manual sentinel did not recover."
                end if
            on error reasonText number reasonNumber
                set failureText to "failed|" & reasonNumber & "|" & reasonText
            end try
            my restoreSession(pidText, planPath, controlPath, oldSettings)
            if failureText is not "" then return observations & linefeed & failureText
            return observations & linefeed & "closed"
        end tell
    end timeout
end run
