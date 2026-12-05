-- Open a workbook (argument 1), and for each further argument after the copy's path (argument 2),
-- a range of the active sheet: select it and add a conditional format as a person does in Excel
-- for Mac (Format > Conditional Formatting..., the Manage Rules dialog's +, the New Formatting
-- Rule dialog's OK as it opens, then Manage Rules' OK); then save the copy and close it. Needs
-- Accessibility for System Events. Alerts are off while it runs and restored on every exit path.
-- Touches no other open workbook.
on waitFor(windowName)
	tell application "System Events" to tell process "Microsoft Excel"
		repeat 20 times
			if exists window windowName then return true
			delay 0.5
		end repeat
	end tell
	error "no window " & windowName
end waitFor

on run argv
	set xlPath to item 1 of argv
	set xlCopy to item 2 of argv
	set xlName to do shell script "basename " & quoted form of xlPath
	set xlCopyName to do shell script "basename " & quoted form of xlCopy
	tell application "Microsoft Excel"
		if exists workbook xlName then error "already open in Excel, close it first: " & xlName
		if exists workbook xlCopyName then error "already open in Excel, close it first: " & xlCopyName
		set display alerts to false
		try
			open workbook workbook file name xlPath update links do not update links
			set xlWb to workbook xlName
			activate object xlWb
			activate
		on error errMsg number errNum
			set display alerts to true
			error errMsg number errNum
		end try
	end tell
	try
		repeat with k from 3 to count of argv
			tell application "Microsoft Excel" to select range (item k of argv) of active sheet
			delay 1
			tell application "System Events" to tell process "Microsoft Excel"
				set frontmost to true
				click menu item "Conditional Formatting..." of menu "Format" of menu bar 1
			end tell
			my waitFor("Manage Rules")
			tell application "System Events" to tell process "Microsoft Excel"
				click button "+" of window "Manage Rules"
				delay 2
				if name of front window is "Manage Rules" then error "no New Formatting Rule dialog"
				click button "OK" of front window
				delay 1
			end tell
			my waitFor("Manage Rules")
			tell application "System Events" to tell process "Microsoft Excel"
				click button "OK" of window "Manage Rules"
			end tell
			delay 1
		end repeat
		tell application "Microsoft Excel"
			save workbook as xlWb filename xlCopy file format workbook normal file format
			close workbook xlCopyName saving no
			set display alerts to true
		end tell
	on error errMsg number errNum
		try
			tell application "System Events" to key code 53
			delay 0.5
			tell application "System Events" to key code 53
		end try
		tell application "Microsoft Excel"
			try
				close workbook xlName saving no
			end try
			try
				close workbook xlCopyName saving no
			end try
			set display alerts to true
		end tell
		error errMsg number errNum
	end try
	return "ok"
end run
