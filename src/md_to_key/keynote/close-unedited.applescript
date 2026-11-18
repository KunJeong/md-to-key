-- usage: osascript close-unedited.applescript KEY : close the open document saved at the path KEY if it has no unsaved changes, and print "closed"
-- Closing saves the document, so an edit made after the `modified` test reaches KEY, where check_overwrite in talk.py finds the edit.
on run argv
	set target to POSIX path of (POSIX file (item 1 of argv) as alias)
	tell application id "com.apple.Keynote"
		repeat with d in documents
			try
				set saved to POSIX path of ((file of d) as alias)
			on error
				set saved to ""
			end try
			if saved is target and not (modified of d) then
				close d saving yes
				return "closed"
			end if
		end repeat
	end tell
	return ""
end run
