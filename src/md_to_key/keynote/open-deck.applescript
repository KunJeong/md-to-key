-- usage: osascript open-deck.applescript KEY state | KEY close | KEY export OUT.pptx : work on the open document saved at the path KEY
-- state prints "saved". close closes the document and prints "closed". export exports it as PowerPoint, leaves it open, and prints "exported".
-- Each operation prints "unsaved" instead when the document has unsaved changes, and nothing when Keynote has no document saved at KEY.
-- Closing saves the document, so an edit made after the `modified` test reaches KEY instead of being lost.
on run argv
	set target to POSIX path of (POSIX file (item 1 of argv) as alias)
	set operation to item 2 of argv
	tell application id "com.apple.Keynote"
		repeat with d in documents
			try
				set saved to POSIX path of ((file of d) as alias)
			on error
				set saved to ""
			end try
			if saved is target then
				if modified of d then return "unsaved"
				if operation is "state" then return "saved"
				if operation is "close" then
					close d saving yes
					return "closed"
				end if
				if operation is "export" then
					export d to (POSIX file (item 3 of argv)) as Microsoft PowerPoint
					return "exported"
				end if
				error "open-deck.applescript has no operation " & operation
			end if
		end repeat
	end tell
	return ""
end run
