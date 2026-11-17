-- usage: osascript finish.applescript DOCNAME OUT.key OUT.pdf "i,j" OUT.pptx : on the open document DOCNAME, set Magic Move on listed slides, make the first row of every table its header row, save, export as PDF and as PowerPoint, close
-- The document is closed even when saving fails, so that the next build does not find it open.
on run argv
	set docName to item 1 of argv
	set outKey to POSIX file (item 2 of argv)
	set outPdf to POSIX file (item 3 of argv)
	set outPptx to POSIX file (item 5 of argv)
	set mm to {}
	if item 4 of argv is not "" then
		set AppleScript's text item delimiters to ","
		set mm to text items of (item 4 of argv)
		set AppleScript's text item delimiters to ""
	end if
	tell application id "com.apple.Keynote"
		set d to first document whose name is docName
		try
			repeat with i in mm
				set transition properties of slide (i as integer) of d to {transition effect:magic move, transition duration:1.0}
			end repeat
			-- Keynote imports the header row of a PowerPoint table as an ordinary row.
			repeat with s in slides of d
				repeat with t in tables of s
					set header row count of t to 1
				end repeat
			end repeat
			save d in outKey
			export d to outPdf as PDF
			export d to outPptx as Microsoft PowerPoint
		on error msg
			close d saving no
			error msg
		end try
		close d saving no
	end tell
end run
