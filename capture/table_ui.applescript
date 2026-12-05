-- Open a workbook (argument 1), select a range (argument 3) of its first sheet, make a table of it
-- as a person does (Command-T, Excel's Create Table dialog), with "My table has headers" unchecked,
-- then save it as argument 2 and close it. Returns the checkbox's state as the dialog opened
-- ("checked" or "unchecked"). Needs Accessibility for System Events. Non-interactive otherwise:
-- alerts are off while it runs and restored on every exit path. Touches no other open workbook.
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
			select range xlRange of active sheet
			activate
		on error errMsg number errNum
			set display alerts to true
			error errMsg number errNum
		end try
	end tell
	set opened to "absent"
	try
		delay 1
		tell application "System Events"
			tell process "Microsoft Excel"
				set frontmost to true
				keystroke "t" using command down
				set found to missing value
				repeat 20 times
					delay 0.5
					try
						set found to (first checkbox of (entire contents of front window) whose name contains "headers")
						exit repeat
					end try
				end repeat
				if found is missing value then error "no Create Table dialog with a headers checkbox"
				if (value of found as integer) is 1 then
					set opened to "checked"
					click found
					delay 0.5
					if (value of found as integer) is 1 then error "the headers checkbox stayed checked"
				else
					set opened to "unchecked"
				end if
				keystroke return
			end tell
		end tell
		delay 1
		tell application "Microsoft Excel"
			save workbook as xlWb filename xlCopy file format workbook normal file format
			close workbook xlCopyName saving no
			set display alerts to true
		end tell
	on error errMsg number errNum
		try
			tell application "System Events" to key code 53 -- Escape, should the dialog be open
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
	return opened
end run
