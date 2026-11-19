-- usage: osascript open.applescript FILE : open FILE in Keynote, which stays behind the other apps, and print the name of its document
on run argv
	tell application id "com.apple.Keynote"
		return name of (open (POSIX file (item 1 of argv)))
	end tell
end run
