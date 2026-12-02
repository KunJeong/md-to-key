-- usage: osascript finish.applescript DOCNAME OUT.key "i,j" : on the open document DOCNAME, set a dissolve on listed slides, make the first row of every table its header row, show slide numbers, save as OUT.key, close
-- The document is closed even when saving fails, so that the next build does not find it open.
on run argv
	set docName to item 1 of argv
	set outKey to POSIX file (item 2 of argv)
	set steps to {}
	if item 3 of argv is not "" then
		set AppleScript's text item delimiters to ","
		set steps to text items of (item 3 of argv)
		set AppleScript's text item delimiters to ""
	end if
	tell application id "com.apple.Keynote"
		set d to first document whose name is docName
		try
			-- An unsaved document that changes is auto-saved into Keynote's default folder, so the deck gets its file
			-- before the first change.
			save d in outKey
			-- Magic Move fades out a text box and fades in the next one whenever their texts differ, even when the two
			-- texts start with the same words. A dissolve leaves unchanged the pixels that two slides share.
			repeat with i in steps
				set transition properties of slide (i as integer) of d to {transition effect:dissolve, transition duration:0.2}
			end repeat
			-- Keynote's PowerPoint import shows the number of each slide that has a slide number placeholder, and only
			-- this switch shows it on slides added later. It shows the number on the cover and on unnumbered slides
			-- too, whose layouts draw it transparent.
			set slide numbers showing of d to true
			-- Keynote imports the header row of a PowerPoint table as an ordinary row.
			repeat with s in slides of d
				repeat with t in tables of s
					set header row count of t to 1
				end repeat
			end repeat
			save d
		on error msg
			close d saving no
			error msg
		end try
		close d saving no
	end tell
end run
