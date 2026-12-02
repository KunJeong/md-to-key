-- usage: osascript open.applescript APP FILE STEM : open FILE with the Keynote at APP, which stays behind the other apps, and print the name of its document once Keynote lists it, or nothing when Keynote lists no new document within 60 seconds
-- Keynote is sandboxed, and its own open command fails on a file that Keynote has not opened before, so the file goes to Keynote through Launch Services.
-- Keynote usually names the document STEM, but it adds a number such as "talk 2" when the name was in use recently, so the new document is the one whose name was not listed before.
on run argv
	set {keynoteApp, filePath, stem} to argv
	set listedBefore to {}
	if application id "com.apple.Keynote" is running then
		tell application id "com.apple.Keynote" to set listedBefore to name of every document
	end if
	do shell script "open -g -a " & quoted form of keynoteApp & " " & quoted form of filePath
	repeat 600 times
		tell application id "com.apple.Keynote" to set names to name of every document
		considering case
			repeat with n in names
				set n to contents of n
				if n starts with stem and listedBefore does not contain n then return n
			end repeat
		end considering
		delay 0.1
	end repeat
	return ""
end run
