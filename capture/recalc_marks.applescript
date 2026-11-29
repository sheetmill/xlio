-- Open a workbook (argument 1) in Excel for Mac and, while it is open, read the string values of
-- the cells named in argument 3 (comma-separated), clear the contents of the cell argument 2,
-- read them again, calculate, and read them a third time. Returns the three reads, one line
-- each, tab-separated. Closes the workbook without saving. Non-interactive: alerts are off while
-- it runs and restored on every exit path. Touches no other open workbook.
on run argv
	set xlPath to item 1 of argv
	set cleared to item 2 of argv
	set AppleScript's text item delimiters to ","
	set refs to text items of (item 3 of argv)
	set AppleScript's text item delimiters to ""
	set xlName to do shell script "basename " & quoted form of xlPath
	set tb to tab -- the separator, taken before the tell block
	set lf to linefeed
	set out to ""
	tell application "Microsoft Excel"
		if exists workbook xlName then error "already open in Excel, close it first: " & xlName
		set display alerts to false
		try
			open workbook workbook file name xlPath
			repeat 20 times
				if exists workbook xlName then exit repeat
				delay 0.25
			end repeat
			set xlSheet to worksheet 1 of workbook xlName
			repeat with pass from 1 to 3
				if pass is 2 then clear contents range cleared of xlSheet
				if pass is 3 then calculate
				set line_ to ""
				repeat with k from 1 to count of refs
					set v to string value of range (item k of refs) of xlSheet
					if k > 1 then set line_ to line_ & tb
					set line_ to line_ & v
				end repeat
				set out to out & line_ & lf
			end repeat
			close workbook xlName saving no
			set display alerts to true
		on error errMsg number errNum
			try
				close workbook xlName saving no
			end try
			set display alerts to true
			error errMsg number errNum
		end try
	end tell
	return out
end run
