-- Open a text file (argument 1) in Excel for Mac as fixed-width text, with the column breaks
-- and types of argument 2 ("0:general,10:text,15:skip": start position and type, a type one of
-- general, text, MDY, DMY, YMD, MYD, DYM, YDM, skip), from argument 3 ("mac", "windows",
-- "dos", or "" to give none), then read rows 1 to argument 4 and columns 1 to argument 5 while
-- it is open: each cell's string value, the class of its value, its formula and its number
-- format. Argument 2 empty gives no field info; argument 6, if given, is the start row.
-- Returns one line per cell: row, column, shown, class, formula, number format, tab-separated,
-- with a backslash, a tab, a line feed and a return in the shown text and the formula written as
-- \\, \t, \n and \r. Non-interactive: alerts are off while it runs and restored on every exit path.
-- Touches no other open workbook.
on fieldType(t)
	tell application "Microsoft Excel"
		if t is "general" then return general format
		if t is "text" then return text format
		if t is "MDY" then return MDY format
		if t is "DMY" then return DMY format
		if t is "YMD" then return YMD format
		if t is "MYD" then return MYD format
		if t is "DYM" then return DYM format
		if t is "YDM" then return YDM format
		if t is "skip" then return skip column
	end tell
	error "unknown column type: " & t
end fieldType

on escaped(s)
	set out to ""
	repeat with ch in (characters of s)
		set ch to ch as text
		if ch is "\\" then
			set out to out & "\\\\"
		else if ch is tab then
			set out to out & "\\t"
		else if ch is linefeed then
			set out to out & "\\n"
		else if ch is return then
			set out to out & "\\r"
		else
			set out to out & ch
		end if
	end repeat
	return out
end escaped

on run argv
	set xlPath to item 1 of argv
	set spec to item 2 of argv
	set originName to item 3 of argv
	set nRows to (item 4 of argv) as integer
	set nCols to (item 5 of argv) as integer
	set startRow to 1
	if (count of argv) > 5 then set startRow to (item 6 of argv) as integer
	set xlName to do shell script "basename " & quoted form of xlPath
	set tb to tab -- the separator, taken before the tell block
	set lf to linefeed
	set AppleScript's text item delimiters to ","
	set specItems to {}
	if spec is not "" then set specItems to text items of spec
	set fields to {}
	repeat with s in specItems
		set AppleScript's text item delimiters to ":"
		set parts to text items of (s as text)
		set end of fields to {(item 1 of parts) as integer, my fieldType(item 2 of parts)}
	end repeat
	set AppleScript's text item delimiters to ""
	set letters to "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
	set out to ""
	tell application "Microsoft Excel"
		if exists workbook xlName then error "already open in Excel, close it first: " & xlName
		set display alerts to false
		try
			if fields is {} then
				open text file filename xlPath start row startRow data type fixed width
			else if originName is "mac" then
				open text file filename xlPath origin Macintosh start row startRow data type fixed width field info fields
			else if originName is "windows" then
				open text file filename xlPath origin MSWindows start row startRow data type fixed width field info fields
			else if originName is "dos" then
				open text file filename xlPath origin MSDos start row startRow data type fixed width field info fields
			else
				open text file filename xlPath start row startRow data type fixed width field info fields
			end if
			repeat 20 times
				if exists workbook xlName then exit repeat
				delay 0.25
			end repeat
			set xlSheet to worksheet 1 of workbook xlName
			set column width of range "A:Z" of xlSheet to 40 -- so that no text is cut to #
			repeat with r from 1 to nRows
				repeat with c from 1 to nCols
					set xlCell to range ((character c of letters) & r) of xlSheet
					set t to string value of xlCell
					try
						set k to (class of (value of xlCell)) as text
					on error
						set k to "?"
					end try
					set f to formula of xlCell
					set nf to number format of xlCell
					set out to out & r & tb & c & tb & (my escaped(t)) & tb & k & tb & (my escaped(f)) & tb & nf & lf
				end repeat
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
