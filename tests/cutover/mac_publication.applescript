use framework "Foundation"
use scripting additions
on encodeTable(block)
    set whole to current application's NSArray's arrayWithArray:block
    set encoded to current application's NSJSONSerialization's dataWithJSONObject:whole options:0 |error|:(missing value)
    if encoded is missing value then error "Cannot encode worksheet cells."
    return ((current application's NSString's alloc()'s initWithData:encoded encoding:(current application's NSUTF8StringEncoding)) as text)
end encodeTable

-- Read all seven output ranges without converting numbers to AppleScript display text.
on run argv
    set bookPath to item 1 of argv
    set hfsPath to (POSIX file bookPath) as text
    set blocks to {}
    with timeout of 90 seconds
        tell application "Microsoft Excel"
            if (count workbooks) is not 1 then error "Expected one private workbook."
            set held to active workbook
            if (full name of held) is not in {bookPath, hfsPath} then error "The open workbook changed."
            set stateSheet to worksheet "Engine_State" of held
            set end of blocks to value2 of range "B6:B10" of stateSheet
            repeat with i from 2 to (count argv) by 2
                set currentSheet to worksheet (item i of argv) of held
                set end of blocks to value2 of range (item (i + 1) of argv) of currentSheet
            end repeat
        end tell
    end timeout
    return my encodeTable(blocks)
end run
