-- Fixed operations on the one disposable fixture workbook, for tests/engine_state_mac.py.
-- open, close and save follow tests/shared_state_mac.applescript. run and call start the
-- engine's macros, edit types a number into an input cell, text types the one text a case
-- uses into an input cell, formula types the one volatile formula a case uses into an input
-- cell, settings reads what a run must give back: Excel's settings and each sheet's
-- protection, facts runs the facts mode of the parity harness on a fixture folder, funding runs its
-- funding modes (tests/engine_funding_mac.py) on one, and market runs a market mode of it (unit
-- K-7a) on one.
on run argv
    set actionName to item 1 of argv
    set expectedName to item 2 of argv
    set expectedPath to item 3 of argv
    set expectedHfs to (POSIX file expectedPath) as text
    if actionName is "open" then
        set hashLine to do shell script "/usr/bin/shasum -a 256 " & quoted form of expectedPath
        if hashLine does not start with ((item 4 of argv) & "  ") then error "The session workbook fingerprint differs."
        set excelBundle to POSIX path of (path to application "Microsoft Excel")
    end if
    with timeout of 600 seconds
        tell application "Microsoft Excel"
            if actionName is "open" then
                if (count workbooks) is not 0 then error "Use an empty Excel session. The open workbooks were left in place."
                set priorSecurity to automation security
                try
                    open workbook workbook file name expectedPath update links do not update links read only false ignore read only recommended true add to mru false
                    if (count workbooks) is not 1 then error "Expected exactly one disposable test workbook."
                    set book to active workbook
                    set actualPath to full name of book
                    if (name of book) is not expectedName or (actualPath is not expectedPath and actualPath is not expectedHfs) then error "Excel opened a different workbook."
                    if automation security is not priorSecurity then error "Excel's automation security setting changed."
                    if calculation is not calculation automatic then error "Use the existing Automatic calculation setting for the test."
                    return "policy-unchanged|" & excelBundle
                on error originalMessage number originalNumber
                    try
                        if (count workbooks) is 1 then
                            set book to active workbook
                            set actualPath to full name of book
                            if (name of book) is expectedName and (actualPath is expectedPath or actualPath is expectedHfs) then close book saving no
                        end if
                    on error cleanupMessage
                        error (originalMessage & " Excel could not close the disposable workbook. " & cleanupMessage) number originalNumber
                    end try
                    error originalMessage number originalNumber
                end try
            end if
            if (count workbooks) is not 1 then error "Expected exactly one disposable test workbook."
            set book to active workbook
            set actualPath to full name of book
            if (name of book) is not expectedName or (actualPath is not expectedPath and actualPath is not expectedHfs) then error "Excel has a different workbook open."
            if actionName is "close" then
                close book saving no
                if (count workbooks) is not 0 then error "Excel did not close the exact workbook."
                return "closed"
            end if
            if actionName is "base-state" then
                if expectedName is not "base-plan.xlsm" then error "Unexpected base workbook."
                if (do shell script "/usr/bin/pgrep -x 'Microsoft Excel'") is not (item 4 of argv) then error "Excel changed."
                considering case
                    if actualPath is not expectedPath and actualPath is not expectedHfs then error "Unexpected base path."
                end considering
                if calculation is not calculation automatic then error "Calculation mode changed."
                set planStatus to value of range "B2" of worksheet "Engine_State" of book
                set reportCount to value of range "Q2" of worksheet "Report_Data" of book
                set saveFlag to "dirty"
                if saved of book then set saveFlag to "saved"
                return (planStatus as text) & "|" & reportCount & "|" & saveFlag
            end if
            if actionName is "save" then
                save book
                return "saved"
            end if
            if actionName is "run" then
                run VB macro ("'" & expectedName & "'!EngineTest_Run") arg1 ((item 4 of argv) as integer) arg2 ((item 5 of argv) as integer)
                return (run VB macro ("'" & expectedName & "'!EngineRunner_LastOutcome")) as text
            end if
            if actionName is "facts" then
                -- The facts mode of the parity harness (tests/engine_facts_mac.py): the macro reads
                -- the fixture folder inside Excel's container and always leaves done.txt there.
                with timeout of 1800 seconds
                    run VB macro ("'" & expectedName & "'!ParityFacts_RunIn") arg1 (item 4 of argv)
                end timeout
                return "ran"
            end if
            if actionName is "funding" then
                -- The funding modes of the parity harness (tests/engine_funding_mac.py): the macro reads
                -- the fixture folder inside Excel's container and always leaves done.txt there.
                with timeout of 3600 seconds
                    run VB macro ("'" & expectedName & "'!ParityFunding_RunIn") arg1 (item 4 of argv)
                end timeout
                return "ran"
            end if
            if actionName is "market" then
                -- A market mode of the parity harness (tests/engine_market_mac.py): the macro reads the
                -- fixture folder inside Excel's container and always leaves done.txt there.
                with timeout of 1800 seconds
                    run VB macro ("'" & expectedName & "'!ParityMarket_RunIn") arg1 (item 4 of argv)
                end timeout
                return "ran"
            end if
            if actionName is "call" then
                set macroName to item 4 of argv
                if macroName is not in {"CalculatePlan", "CalculateMarket", "CancelCalculate", "ViewPath"} then error "Unknown engine macro."
                run VB macro ("'" & expectedName & "'!" & macroName)
                return (run VB macro ("'" & expectedName & "'!EngineRunner_LastOutcome")) as text
            end if
            if actionName is "logical-transfer" then
                if (do shell script "/usr/bin/pgrep -x 'Microsoft Excel'") is not (item 4 of argv) then error "Excel changed."
                considering case
                    if expectedName is not "input-check.xlsm" or (name of book) is not expectedName then error "Unexpected logical workbook."
                    if actualPath is not expectedPath and actualPath is not expectedHfs then error "Unexpected logical path."
                end considering
                if calculation is not calculation automatic then error "Expected Automatic calculation."
                set probeAction to item 5 of argv
                set probeCell to range "E28" of worksheet "Plan Inputs" of book
                set statusSheet to worksheet "Engine_State" of book
                if (value2 of range "B4" of worksheet "Plan Inputs" of book) is not 1 then error "Expected scenario one."
                if (value of range "K35" of statusSheet) is not "Plan Inputs!E28" then error "Logical entry moved."
                if probeAction is "boolean" then
                    if (has formula of probeCell) or (value2 of probeCell) is not 15000 then error "Unexpected inactive balance."
                    if (value of range "B2" of statusSheet) is not "current" then error "Expected current opening plan."
                    set value2 of probeCell to true
                else if probeAction is "text" then
                    set value of probeCell to "'TRUE"
                else if probeAction is in {"restored", "retry"} then
                    set value2 of probeCell to true
                else if probeAction is "error" then
                    set formula of probeCell to "=NA()"
                else if probeAction is not in {"committed", "after"} then
                    error "Unexpected logical entry stage."
                end if
                if probeAction is in {"error", "after"} then
                    if not (has formula of probeCell) then error "Missing error formula."
                    if (formula of probeCell) is not "=NA()" or (string value of probeCell) is not "#N/A" then error "Expected an error."
                    set observedKind to "error"
                    set observedMarker to (string value of range "L35" of statusSheet) & "|"
                else
                    if (has formula of probeCell) then error "Expected a literal entry."
                    set heldValue to value2 of probeCell
                    if probeAction is "text" then
                        considering case
                            if (class of heldValue) is not text or heldValue is not "TRUE" then error "Expected literal TRUE text."
                        end considering
                        set observedKind to "text"
                    else
                        if (class of heldValue) is not boolean or heldValue is not true then error "Expected a literal logical TRUE."
                        set observedKind to "logical"
                    end if
                    set observedMarker to value2 of range "L35" of statusSheet
                end if
                set planStatus to value of range "B2" of statusSheet
                set reportCount to value2 of range "Q2" of worksheet "Report_Data" of book
                if (class of reportCount) is not real and (class of reportCount) is not integer then error "Expected report count."
                if reportCount is not 0 and reportCount is not 61 then error "Wrong logical report count."
                return observedKind & "|" & observedMarker & planStatus & "|" & (reportCount as integer)
            end if
            if actionName is "precision-transfer" then
                if expectedName is not "input-check.xlsm" then error "Unexpected precision workbook."
                if (do shell script "/usr/bin/pgrep -x 'Microsoft Excel'") is not (item 4 of argv) then error "Excel changed."
                considering case
                    if actualPath is not expectedPath and actualPath is not expectedHfs then error "Unexpected precision path."
                end considering
                if calculation is not calculation automatic then error "Expected Automatic calculation."
                set probeAction to item 5 of argv
                set directionText to item 6 of argv
                if directionText is not in {"-1", "1"} then error "Unexpected input direction."
                set probeCell to range "D29" of worksheet "Plan Inputs" of book
                set statusSheet to worksheet "Engine_State" of book
                if (value of range "K39" of statusSheet) is not "Plan Inputs!D29" then error "Precision entry moved."
                set observedKind to "literal"
                if probeAction is "formula" then
                    if (has formula of probeCell) or (value2 of probeCell) is not 20000 then error "Unexpected original balance."
                    if directionText is "-1" then
                        set formula of probeCell to "=20000-2^-38"
                    else
                        set formula of probeCell to "=20000+2^-38"
                    end if
                    set observedKind to "formula"
                else if probeAction is "literal" then
                    if not (has formula of probeCell) then error "Missing transfer source."
                    set sourceValue to value2 of probeCell
                    set value2 of probeCell to sourceValue
                else if probeAction is not "after" then
                    error "Unexpected transfer stage."
                end if
                if (has formula of probeCell) is not (observedKind is "formula") then error "Unexpected input type."
                set ticks to ((value2 of probeCell) - 20000.0) * 274877906944.0
                if ticks is not (directionText as integer) then error "Input digits changed."
                set observedError to string value of range "L39" of statusSheet
                set planStatus to value of range "B2" of statusSheet
                set reportCount to value of range "Q2" of worksheet "Report_Data" of book
                if reportCount is not 0 then error "Stale figures still available."
                return observedKind & "|" & directionText & "|" & planStatus & "|" & observedError & "|0"
            end if
            if actionName is "precision" then
                if expectedName is not "input-check.xlsm" then error "Wrong precision test workbook."
                set probeCell to range (item 4 of argv) of worksheet "Plan Inputs" of book
                set probeAction to item 5 of argv
                if probeAction is "restore" then
                    set value of probeCell to ((item 6 of argv) as real)
                else if probeAction is "literal" then
                    set value of probeCell to 62
                else if probeAction is in {"=62", "=62-2^-47", "=62+2^-47", "=62-2^-46", "=62+2^-46"} then
                    set formula of probeCell to probeAction
                else if probeAction is not "status" then
                    error "Unknown precision check."
                end if
                calculate
                return (value of range "B2" of worksheet "Engine_State" of book) as text
            end if
            if actionName is "edit" then
                set value of range (item 5 of argv) of worksheet (item 4 of argv) of book to ((item 6 of argv) as real)
                calculate
                return "edited"
            end if
            if actionName is "text" then
                -- As a user types 'TRUE. Without the apostrophe Excel reads the entry TRUE as the
                -- logical value; with it the cell holds the text, and the apostrophe is not part of
                -- it. The case reads the saved cell back and fails unless it holds the text TRUE.
                if (item 6 of argv) is not "TRUE" then error "Unknown engine state text."
                set value of range (item 5 of argv) of worksheet (item 4 of argv) of book to ("'" & (item 6 of argv))
                calculate
                return "edited"
            end if
            if actionName is "formula" then
                if (item 6 of argv) is not "=RAND()" then error "Unknown engine state formula."
                set formula of range (item 5 of argv) of worksheet (item 4 of argv) of book to (item 6 of argv)
                calculate
                return "edited"
            end if
            if actionName is "settings" then
                -- One labelled line per setting, so a difference names its setting. The mouse pointer
                -- is not read: "cursor as text" is not a property of Excel's dictionary.
                -- Excel for Mac reports its own status bar as the text "false" before any macro has
                -- set the bar and as "FALSE" after VBA hands it back with StatusBar = False. In both
                -- states the bar shows Excel's own text (seen as "Ready" in Excel 16.115), so the two
                -- spellings are one state; any other text is compared exactly.
                set statusText to (status bar as text)
                ignoring case
                    if statusText is "false" then set statusText to "Excel's own"
                end ignoring
                set observed to {"calculation=" & (calculation as text), "enable events=" & (enable events as text), "screen updating=" & (screen updating as text), "display status bar=" & (display status bar as text), "status bar=" & statusText, "enable cancel key=" & (enable cancel key as text)}
                repeat with sheetIndex from 1 to (count worksheets of book)
                    set target to worksheet sheetIndex of book
                    set end of observed to "sheet " & (name of target) & "=" & (protect contents of target as text) & "/" & (protect drawing objects of target as text) & "/" & (protect scenarios of target as text) & "/" & (protection mode of target as text)
                end repeat
                set AppleScript's text item delimiters to linefeed
                return observed as text
            end if
            error "Unknown engine state action."
        end tell
    end timeout
end run
