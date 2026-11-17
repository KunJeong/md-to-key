-- usage: osascript notes-set.applescript DOCNAME N TEXT
-- Replaces the presenter notes of slide N in the open document DOCNAME.
on run argv
	tell application id "com.apple.Keynote"
		set d to first document whose name is (item 1 of argv)
		set presenter notes of slide ((item 2 of argv) as integer) of d to (item 3 of argv)
	end tell
end run
