-- usage: osascript publish.applescript DOCNAME OUT.pdf OUT.pptx close|keep : export the open document DOCNAME as PDF and as PowerPoint, then close it without saving or keep it open
-- Exporting leaves the document without unsaved changes, so a kept document does not stop the next build.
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
		if item 4 of argv is "close" then close d saving no
	end tell
end run
