-- Open a workbook (argument 1) and save it twice in the same session: as an .xlsx workbook under
-- another name (argument 2), then as an .xlsb one (argument 3); close it. Non-interactive: alerts
-- are off while it runs and restored on every exit path. Touches no other open workbook.
on run argv
	set xlPath to item 1 of argv
	set xlTwin to item 2 of argv
	set xlBinary to item 3 of argv
	set xlName to do shell script "basename " & quoted form of xlPath
	set xlTwinName to do shell script "basename " & quoted form of xlTwin
	set xlBinaryName to do shell script "basename " & quoted form of xlBinary
	tell application "Microsoft Excel"
		-- A workbook of one of these names already open in Excel is someone's: leave it and stop.
		repeat with n in {xlName, xlTwinName, xlBinaryName}
			if exists workbook (n as text) then error "already open in Excel, close it first: " & n
		end repeat
		set display alerts to false
		try
			open workbook workbook file name xlPath update links do not update links
			save workbook as (workbook xlName) filename xlTwin file format workbook normal file format
			save workbook as (workbook xlTwinName) filename xlBinary file format Excel binary file format
			close workbook xlBinaryName saving no
			set display alerts to true
		on error errMsg number errNum
			repeat with n in {xlName, xlTwinName, xlBinaryName}
				try
					close workbook (n as text) saving no
				end try
			end repeat
			set display alerts to true
			error errMsg number errNum
		end try
	end tell
	return "ok"
end run
