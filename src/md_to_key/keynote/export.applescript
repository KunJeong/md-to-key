-- usage: osascript export.applescript DOCNAME OUT.pptx : export the open document DOCNAME as PowerPoint, close it without saving
on run argv
	set outPptx to POSIX file (item 2 of argv)
	tell application id "com.apple.Keynote"
		set d to first document whose name is (item 1 of argv)
		try
			export d to outPptx as Microsoft PowerPoint
		on error msg
			close d saving no
			error msg
		end try
		close d saving no
	end tell
end run
