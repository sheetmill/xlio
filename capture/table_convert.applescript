-- Open a workbook (argument 1), convert the table on its sheet "Data" to a range, save it as
-- argument 2 and close it. Argument 3 is the route: "ui" (as a person does: the cell argument 4
-- selected, the ribbon's Table tab, Convert to Range, the question answered with Return, by
-- System Events) or "script" (AppleScript's convert to range on the sheet's first table). Needs
-- Accessibility for System Events on the "ui" route. Alerts are off while it runs and restored on
-- every exit path. Touches no other open workbook.
on run argv
	set xlPath to item 1 of argv
	set xlCopy to item 2 of argv
	set route to item 3 of argv
	set xlCell to item 4 of argv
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
		if route is "script" then
			tell application "Microsoft Excel" to convert to range list object 1 of worksheet "Data" of xlWb
		else
			tell application "Microsoft Excel" to select range xlCell of worksheet "Data" of xlWb
			delay 1
			tell application "System Events" to tell process "Microsoft Excel"
				set frontmost to true
				set tabButton to my findIn(window 1, "AXRadioButton", "Table", 5)
				if tabButton is missing value then error "no ribbon tab Table"
				click tabButton
				delay 1
				set found to my findIn(window 1, "", "Convert to Range", 10)
				if found is missing value then error "nothing labeled Convert to Range on the Table tab"
				click found
				delay 2
				keystroke return
			end tell
			delay 2
		end if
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

-- An element's name, else its description, else "".
on label(e)
	tell application "System Events"
		try
			set n to name of e
			if n is not missing value then return n as text
		end try
		try
			set n to description of e
			if n is not missing value then return n as text
		end try
	end tell
	return ""
end label

-- The first element under root (breadth first, at most depth levels down) of the role and label.
on findIn(root, wantRole, wantName, depth)
	tell application "System Events"
		set level to {root}
		repeat depth times
			set nextLevel to {}
			repeat with p in level
				try
					set kids to UI elements of p
				on error
					set kids to {}
				end try
				repeat with e in kids
					try
						if (wantRole is "" or (role of e) as text is wantRole) and my label(e) is wantName then return e
					end try
					set end of nextLevel to e
				end repeat
			end repeat
			set level to nextLevel
		end repeat
	end tell
	return missing value
end findIn
