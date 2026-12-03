-- Open a workbook (argument 1) without updating links, run each further argument as a statement
-- of Excel's AppleScript dictionary (such as: set bold of font object of range "B2" of active
-- sheet to true), then save it as argument 2 and close it. A statement Excel refuses stops the
-- run with its error. Non-interactive: alerts are off while it runs and restored on every exit
-- path. Touches no other open workbook.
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
		on error errMsg number errNum
			set display alerts to true
			error errMsg number errNum
		end try
	end tell
	try
		repeat with k from 3 to count of argv
			run script ("tell application \"Microsoft Excel\" to " & (item k of argv))
		end repeat
		tell application "Microsoft Excel"
			save workbook as xlWb filename xlCopy file format workbook normal file format
			close workbook xlCopyName saving no
			set display alerts to true
		end tell
	on error errMsg number errNum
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
