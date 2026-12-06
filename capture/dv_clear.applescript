-- Open a workbook (argument 1), clear the data validation of a range (argument 3) on its sheet
-- "Data" as a person does (the range selected, Data > Validation..., a question about the
-- selection answered with Return, Clear All, OK, by System Events), save it as argument 2 and
-- close it. Needs Accessibility for System Events. Alerts are off while it runs and restored on
-- every exit path. Touches no other open workbook.
on run argv
	set xlPath to item 1 of argv
	set xlCopy to item 2 of argv
	set xlRange to item 3 of argv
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
			activate object worksheet "Data" of xlWb
			activate
		on error errMsg number errNum
			set display alerts to true
			error errMsg number errNum
		end try
	end tell
	try
		tell application "Microsoft Excel" to select range xlRange of worksheet "Data" of xlWb
		delay 1
		tell application "System Events" to tell process "Microsoft Excel"
			set frontmost to true
			click menu item "Validation..." of menu "Data" of menu bar 1
			delay 2
			if not (exists button "Clear All" of window 1) then
				-- a question about the selection first
				keystroke return
				delay 2
			end if
			if not (exists button "Clear All" of window 1) then
				set AppleScript's text item delimiters to ", "
				error "no Clear All: " & ((name of window 1) as text) & " | " & ((name of buttons of window 1) as text)
			end if
			click button "Clear All" of window 1
			delay 1
			click button "OK" of window 1
		end tell
		delay 2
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
