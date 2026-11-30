-- Open a workbook (argument 1), show its active sheet at zoom 100 scrolled to A1 with the
-- selection parked at Z200, and capture the main display into a PNG (argument 2). Closes the
-- workbook without saving. Non-interactive: alerts are off while it runs and restored on every
-- exit path. Touches no other open workbook.
on run argv
	set xlPath to item 1 of argv
	set shotPath to item 2 of argv
	set xlName to do shell script "basename " & quoted form of xlPath
	tell application "Microsoft Excel"
		if exists workbook xlName then error "already open in Excel, close it first: " & xlName
		set display alerts to false
		try
			open workbook workbook file name xlPath
			repeat 20 times
				if exists workbook xlName then exit repeat
				delay 0.25
			end repeat
			activate object workbook xlName
			activate
			set zoom of active window to 100
			select (range "Z200" of active sheet)
			set scroll row of active window to 1
			set scroll column of active window to 1
		on error errMsg number errNum
			try
				close workbook xlName saving no
			end try
			set display alerts to true
			error errMsg number errNum
		end try
	end tell
	delay 2
	try
		do shell script "screencapture -x -m " & quoted form of shotPath
	on error errMsg number errNum
		tell application "Microsoft Excel"
			try
				close workbook xlName saving no
			end try
			set display alerts to true
		end tell
		error errMsg number errNum
	end try
	tell application "Microsoft Excel"
		try
			close workbook xlName saving no
		end try
		set display alerts to true
	end tell
	return shotPath
end run
