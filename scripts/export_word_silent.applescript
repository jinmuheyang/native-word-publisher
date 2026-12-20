-- export_word_silent.applescript
-- Microsoft Word for Mac automation using fixed staging filenames so Word's
-- persistent app-scoped bookmark works permanently after a single folder grant.

on run argv
    if (count of argv) < 3 then
        error "Usage: osascript export_word_silent.applescript <input.docx> <output.pdf|''> <embedded.docx|''>"
    end if

    set inputPosix to item 1 of argv
    set pdfPosix to item 2 of argv
    set embeddedPosix to item 3 of argv

    set AppleScript's text item delimiters to "/"
    set inName to last text item of inputPosix
    set embName to ""
    if embeddedPosix is not "" then
        set embName to last text item of embeddedPosix
    end if
    set AppleScript's text item delimiters to ""

    set inputFile to (POSIX file inputPosix) as alias

    tell application "Microsoft Word"
        set prevAlerts to alerts all
        try
            set prevAlerts to display alerts
            set display alerts to alerts none
        end try
        -- Close any stale staging document left open by an interrupted prior run
        try
            set existingDocs to every document
            repeat with d in existingDocs
                set dName to name of d
                if dName is inName or (embName is not "" and dName is embName) then
                    close d saving no
                end if
            end repeat
        end try
        -- Pass POSIX file object (not plain text path) so macOS attaches sandbox file token.
        -- Open the staging copy writable (closed with `saving no`) so Word can refresh TOC and fields.
        try
            open inputFile without add to recent files
        on error
            open file name inputPosix without confirm conversions and add to recent files
        end try
        delay 0.6
        set doc to missing value
        try
            set openedDocs to every document
            repeat with d in openedDocs
                if (name of d) is inName then
                    set doc to d
                    exit repeat
                end if
            end repeat
        end try
        if doc is missing value then
            set doc to active document
        end if

        -- Use 1-based index specifiers (Word's AppleEvent bridge rejects list-item references from `repeat with x in ...`)
        try
            set tocCount to count of tables of contents of doc
            repeat with i from 1 to tocCount
                try
                    update (table of contents i of doc)
                on error errMsg
                    log "TOC update warning: " & errMsg
                end try
            end repeat
        end try
        try
            set fldCount to count of fields of doc
            repeat with i from 1 to fldCount
                try
                    update field (field i of doc)
                on error errMsg
                    log "Field update warning: " & errMsg
                end try
            end repeat
        end try
        try
            set secCount to count of sections of doc
            repeat with sIdx from 1 to secCount
                try
                    set hdrRange to text object of (get header (section sIdx of doc) index header footer primary)
                    repeat with fIdx from 1 to (count of fields of hdrRange)
                        try
                            update field (field fIdx of hdrRange)
                        end try
                    end repeat
                end try
                try
                    set ftrRange to text object of (get footer (section sIdx of doc) index header footer primary)
                    repeat with fIdx from 1 to (count of fields of ftrRange)
                        try
                            update field (field fIdx of ftrRange)
                        end try
                    end repeat
                end try
                try
                    set fftrRange to text object of (get footer (section sIdx of doc) index header footer first page)
                    repeat with fIdx from 1 to (count of fields of fftrRange)
                        try
                            update field (field fIdx of fftrRange)
                        end try
                    end repeat
                end try
            end repeat
        end try
        delay 0.3

        if pdfPosix is not "" then
            save as doc file name pdfPosix file format format PDF without add to recent files
            delay 0.2
        end if

        if embeddedPosix is not "" then
            save as doc file name embeddedPosix file format format document default embed truetype fonts true without add to recent files
            delay 0.3
        end if

        -- Close ONLY the staging document(s) opened by this run
        try
            set docList to every document
            repeat with d in docList
                set dName to name of d
                if dName is inName or (embName is not "" and dName is embName) then
                    close d saving no
                end if
            end repeat
        end try
        try
            set display alerts to prevAlerts
        end try
    end tell
end run
