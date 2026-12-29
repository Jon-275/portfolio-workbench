-- Exercise the same-name private workbook only. The operator handles the single in-app save.
on requireProcess(ownerPID)
    if (do shell script "/usr/bin/pgrep -x 'Microsoft Excel'") is not ownerPID then error "Excel process changed."
end requireProcess

on ownedBook(ownerPID, bookName, bookPath)
    my requireProcess(ownerPID)
    set hfsPath to (POSIX file bookPath) as text
    tell application "Microsoft Excel"
        if (count workbooks) is not 1 then error "Expected one disposable workbook."
        set book to active workbook
        set actualPath to full name of book
        considering case
            if (name of book) is not bookName or (actualPath is not bookPath and actualPath is not hfsPath) then error "Unexpected workbook."
        end considering
        return book
    end tell
end ownedBook

on integerText(v)
    if v is missing value then return "-"
    if class of v is text then
        if length of v is 0 then return "-"
        error "Expected a numeric control."
    end if
    if (class of v is boolean) or ((v as integer) is not v) then error "Expected a whole number."
    return (v as integer) as text
end integerText

on observeBook(book)
    tell application "Microsoft Excel"
        set engineSheet to worksheet "Engine_State" of book
        set pathSheet to worksheet "Path_Ledger" of book
        set incomeSheet to worksheet "Income_Targeting" of book
        set marketSheet to worksheet "Risk_Data" of book
        set fieldsSeen to {value of range "B2" of engineSheet, value of range "B101" of engineSheet, value of range "Z1" of marketSheet, value of range "H3" of pathSheet}
        repeat with c in {"B3", "E3", "K3"}
            set end of fieldsSeen to my integerText(value of range (contents of c) of pathSheet)
        end repeat
        set end of fieldsSeen to value of range "A4" of pathSheet
        set end of fieldsSeen to my integerText(value of range "Q2" of worksheet "Report_Data" of book)
        set end of fieldsSeen to my integerText(value of range "B30" of worksheet "Risk_Settings" of book)
        set end of fieldsSeen to my integerText(value of range "B21" of incomeSheet)
        set end of fieldsSeen to my integerText(value of range "C24" of incomeSheet)
        set end of fieldsSeen to value of range "Z5" of marketSheet
        set end of fieldsSeen to value of range "AL3" of worksheet "Engine_State" of book
        set AppleScript's text item delimiters to "|"
        return fieldsSeen as text
    end tell
end observeBook

on settingsOf(book)
    tell application "Microsoft Excel"
        set statusText to status bar as text
        ignoring case
            if statusText is "false" then set statusText to "Excel default"
        end ignoring
        set observed to {"calculation=" & (calculation as text), "before save=" & (calculate before save as text), "enable events=" & (enable events as text), "screen updating=" & (screen updating as text), "display alerts=" & (display alerts as text), "display status bar=" & (display status bar as text), "status bar=" & statusText, "enable cancel key=" & (enable cancel key as text), "security=" & (automation security as text), "window=" & (caption of active window as text)}
        repeat with k from 1 to (count worksheets of book)
            set ws to worksheet k of book
            set end of observed to "sheet " & (name of ws) & "=" & (protect contents of ws as text) & "/" & (protect drawing objects of ws as text) & "/" & (protect scenarios of ws as text) & "/" & (protection mode of ws as text)
        end repeat
        set AppleScript's text item delimiters to linefeed
        return observed as text
    end tell
end settingsOf

-- Check raw retained outputs around edits, cancelled attempts and refused views in the same event.
-- Final full-precision verification of every slot uses the Excel-written XML.
on retained(book)
    tell application "Microsoft Excel"
        set pathSheet to worksheet "Path_Ledger" of book
        set kept to {value of range "K3:N3" of pathSheet, value of range "A7:H131" of pathSheet}
        set end of kept to value of range "Z6:Z14" of worksheet "Risk_Data" of book
        set end of kept to value of range "A8:JZ42" of worksheet "Risk_Trials" of book
        set end of kept to value of range "A8:GBH10" of worksheet "Funding_Path_Data" of book
        set end of kept to value of range "A5:V59" of worksheet "Conversion Detail" of book
        set end of kept to value of range "B105:H105" of worksheet "Engine_State" of book
        return kept
    end tell
end retained

on run argv
    set actionName to item 1 of argv
    set ownerPID to item 2 of argv
    set bookName to item 3 of argv
    set bookPath to item 4 of argv
    if bookName is not "portfolioworkbench-model.xlsm" then error "Wrong candidate."
    my requireProcess(ownerPID)
    with timeout of 600 seconds
        tell application "Microsoft Excel"
            if actionName is "open" then
                set hashLine to do shell script "/usr/bin/shasum -a 256 " & quoted form of bookPath
                if hashLine does not start with ((item 5 of argv) & "  ") then error "Candidate fingerprint changed."
                set excelBundle to POSIX path of (path to application "Microsoft Excel")
                my requireProcess(ownerPID)
                if (count workbooks) is not 0 then error "Start with an empty Excel session."
                set priorSecurity to automation security
                open workbook workbook file name bookPath update links do not update links read only false ignore read only recommended true add to mru false
                set book to my ownedBook(ownerPID, bookName, bookPath)
                if automation security is not priorSecurity or calculation is not calculation automatic or (read only of book) then
                    close book saving no
                    error "Check calculation mode, workbook access and existing security."
                end if
                return "policy-unchanged|" & excelBundle
            end if
            set book to my ownedBook(ownerPID, bookName, bookPath)
            if actionName is "close" then
                close book saving no
                if (count workbooks) is not 0 then error "Unexpected workbook after close."
                return "closed"
            end if
            if calculation is not calculation automatic then error "Calculation mode changed."
            if actionName is "settings" then return my settingsOf(book)
            if actionName is "observe" then return my observeBook(book)
            if actionName is "saved" then
                if saved of book then return "saved"
                return "dirty"
            end if
            set prefixText to "'" & bookName & "'!"
            if actionName is "phases" then return (run VB macro (prefixText & "EngineRunner_LastPhases")) as text
            set preserve to false
            if actionName is "edit" then
                set editSheet to item 5 of argv
                set editCell to item 6 of argv
                set newValue to item 7 of argv
                set changeKey to editSheet & "!" & editCell & "=" & newValue
                if changeKey is not in {"Plan Inputs!D12=1902", "Plan Inputs!D16=124", "Plan Inputs!D17=125", "Plan Inputs!D47=Single", "Plan Inputs!D48=2025", "Plan Inputs!D49=0", "Plan Inputs!D50=Single", "Plan Inputs!D51=2026", "Plan Inputs!D52=0", "Risk_Settings!B29=1", "Risk_Settings!B30=137", "Risk_Settings!B30=138", "Income_Targeting!B21=1234", "Income_Targeting!B21=1235", "Path_Ledger!B3=2", "Path_Ledger!B3=1001", "Path_Ledger!B3=1"} then error "Unexpected edit."
                set preserve to (editSheet is not "Plan Inputs" and editCell is not "B29")
            else if actionName is "call" then
                set macroName to item 5 of argv
                if macroName is not in {"CalculatePlan", "CalculateMarket", "ViewPath", "CancelCalculate"} then error "Unknown product macro."
                set preserve to (macroName is "CancelCalculate")
            else if actionName is "run" then
                set runKey to (item 5 of argv) & "/" & (item 6 of argv)
                if runKey is not in {"0/0", "100/0", "200/0", "300/0", "103/2", "203/1", "303/1"} then error "Unknown test route."
                set preserve to (runKey is in {"103/2", "203/1", "303/1"})
                if runKey is "200/0" then set preserve to ((value of range "B3" of worksheet "Path_Ledger" of book) is 2 or (value of range "Z1" of worksheet "Risk_Data" of book) is "stale")
            else
                error "Unknown action."
            end if
            if preserve then set priorValues to my retained(book)
            set book to my ownedBook(ownerPID, bookName, bookPath)
            if actionName is "edit" then
                if newValue is "Single" then
                    set value of range editCell of worksheet editSheet of book to newValue
                else
                    set value of range editCell of worksheet editSheet of book to (newValue as integer)
                end if
                set answerText to "edited"
            else
                if actionName is "call" then
                    run VB macro (prefixText & macroName)
                else
                    run VB macro (prefixText & "EngineTest_Run") arg1 ((item 5 of argv) as integer) arg2 ((item 6 of argv) as integer)
                end if
                set book to my ownedBook(ownerPID, bookName, bookPath)
                set answerText to (run VB macro (prefixText & "EngineRunner_LastOutcome")) as text
            end if
            if preserve then
                considering case
                    if priorValues is not (my retained(book)) then error "Retained values changed."
                end considering
            end if
            return answerText
        end tell
    end timeout
end run
