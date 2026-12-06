-- Make a new workbook in Excel (its defaults: theme, Normal font), name its first sheet "Data",
-- put numbers in B2:C4, save it as argument 1 and close it. Alerts are off while it runs and
-- restored on every exit path. Touches no other open workbook.
on run argv
	set xlCopy to item 1 of argv
	set xlCopyName to do shell script "basename " & quoted form of xlCopy
	tell application "Microsoft Excel"
		set display alerts to false
		try
			set wb to make new workbook
			set name of worksheet 1 of wb to "Data"
			set value of range "B2:C4" of worksheet "Data" of wb to {{1, 2}, {2, 4}, {3, 6}}
			save workbook as wb filename xlCopy file format workbook normal file format
			close workbook xlCopyName saving no
			set display alerts to true
		on error errMsg number errNum
			set display alerts to true
			error errMsg number errNum
		end try
	end tell
	return "ok"
end run
