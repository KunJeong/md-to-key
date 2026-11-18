-- usage: osascript publish.applescript DOCNAME OUT.pdf OUT.pptx : export the open document DOCNAME as PDF and as PowerPoint, close it without saving
on run argv
	tell application id "com.apple.Keynote"
		set d to first document whose name is (item 1 of argv)
		try
			export d to (POSIX file (item 2 of argv)) as PDF
			export d to (POSIX file (item 3 of argv)) as Microsoft PowerPoint
		on error msg
			close d saving no
			error msg
		end try
		close d saving no
	end tell
end run
