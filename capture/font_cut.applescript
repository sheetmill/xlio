-- Open a workbook (argument 1) in Excel for Mac and read rows 1 to argument 2 while it is open:
-- each row's height and the font name Excel reports for its cell in column A. Returns one line
-- per row: height, font name, tab-separated. Non-interactive: alerts are off while it runs and
-- restored on every exit path. Touches no other open workbook.
on run argv
	set xlPath to item 1 of argv
	set n to (item 2 of argv) as integer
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
			repeat with r from 1 to n
				set h to row height of row r of xlSheet
				set f to name of font object of range ("A" & r) of xlSheet
				set out to out & h & tb & f & lf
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
