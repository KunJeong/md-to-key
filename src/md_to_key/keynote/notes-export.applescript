-- usage: osascript notes-export.applescript DOCNAME
-- Prints every slide of the open document DOCNAME as "## N. title" followed by its presenter notes.
-- The title is the title placeholder when shown, else the topmost text item.
on run argv
	set docName to item 1 of argv
	tell application id "com.apple.Keynote"
		set d to first document whose name is docName
		set out to ""
		repeat with i from 1 to (count of slides of d)
			set s to slide i of d
			set t to ""
			try
				if title showing of s then set t to (object text of default title item of s) as text
			end try
			if t is "" then
				set bestY to 100000
				repeat with ti in text items of s
					set p to position of ti
					if (item 2 of p) < bestY and ((object text of ti) as text) is not "" then
						set bestY to item 2 of p
						set t to (object text of ti) as text
					end if
				end repeat
			end if
			set skipMark to ""
			if skipped of s then set skipMark to " (skipped)"
			set out to out & "## " & i & ". " & t & skipMark & linefeed & linefeed & ((presenter notes of s) as text) & linefeed & linefeed
		end repeat
		return out
	end tell
end run
